// SPDX-License-Identifier: AGPL-3.0-only

//! Inspect and edit MS-OVBA reference records without opening referenced files.

use std::{collections::BTreeSet, io::Cursor, ops::Range, sync::Arc};

use super::{MAX_DIRECTORY_BYTES, decompress, read_stream};

mod ado;

pub(super) type ReferenceEnumNames = Arc<BTreeSet<String>>;

#[derive(Clone, Default, PartialEq)]
pub(super) struct ReferenceBindings {
    pub longs: crate::vba_host::ReferenceConstants,
    pub enums: ReferenceEnumNames,
    pub objects: Arc<std::collections::BTreeMap<String, String>>,
}

impl ReferenceBindings {
    /// A browsed interface permits a typed declaration, never activation.
    /// Preserve the host's explicit bindings and their creation policies.
    pub(super) fn with_interfaces<'a>(
        &self, approved: &'a [ibis_vba::AutomationClass],
    ) -> std::borrow::Cow<'a, [ibis_vba::AutomationClass]> {
        let mut result = std::borrow::Cow::Borrowed(approved);
        for (name, object_type) in self.objects.iter() {
            if !approved.iter().any(|class| class.name.eq_ignore_ascii_case(name)) {
                result.to_mut().push(ibis_vba::AutomationClass {
                    name: name.clone(), object_type: object_type.clone(), program_id: String::new(),
                });
            }
        }
        result
    }
}

#[cfg(windows)]
mod registered_windows;

#[derive(Clone)]
pub(super) struct CatalogType {
    pub library: String,
    pub library_id: CatalogLibraryId,
    pub name: String,
    pub priority: usize,
    pub enumeration: bool,
    pub object_type: bool,
    pub members: Vec<CatalogMember>,
}

impl CatalogType {
    pub(super) fn member_detail(&self, name: &str) -> Option<String> {
        let mut members = self.members.iter().filter(|member| reference_names_match(&member.name, name));
        let first = members.next()?;
        let mut result = format!("{}.{}.{}", self.library, self.name, first.name);
        for member in std::iter::once(first).chain(members) {
            if !member.detail.is_empty() {
                result.push('\n');
                result.push_str(&member.detail);
            }
        }
        Some(result)
    }
}

#[derive(Clone)]
pub(super) struct CatalogMember {
    pub name: String,
    pub detail: String,
    pub kind: lsp_types::CompletionItemKind,
    pub result: Option<CatalogReturn>,
    pub enum_value: Option<i32>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) struct CatalogLibraryId {
    pub guid: u128,
    pub major: u16,
    pub minor: u16,
    pub lcid: u32,
}

#[derive(Clone)]
pub(super) struct CatalogReturn {
    pub library_id: CatalogLibraryId,
    pub name: String,
}

pub(super) struct BrowserResult {
    pub message: String,
    pub catalog_type: Option<CatalogType>,
    pub related: Vec<CatalogType>,
}

// Resolve chains only inside the already selected library. A returned type
// from another library needs its own reference and priority.
#[cfg(any(windows, test))]
fn related_types(
    root: &CatalogType,
    mut lookup: impl FnMut(&str) -> Result<Option<Vec<CatalogMember>>, String>,
) -> Result<Vec<CatalogType>, String> {
    use std::collections::{BTreeSet, VecDeque};
    let mut seen = BTreeSet::from([root.name.to_ascii_lowercase()]);
    let mut queue = VecDeque::new();
    let mut related = Vec::new();
    let mut remaining = 8192usize;
    let enqueue = |members: &[CatalogMember], seen: &mut BTreeSet<String>, queue: &mut VecDeque<String>| {
        for target in members.iter().filter_map(|member| member.result.as_ref()) {
            if target.library_id == root.library_id && seen.len() <= 128
                && seen.insert(target.name.to_ascii_lowercase())
            {
                queue.push_back(target.name.clone());
            }
        }
    };
    enqueue(&root.members, &mut seen, &mut queue);
    while let Some(name) = queue.pop_front() {
        let Some(members) = lookup(&name)? else { continue };
        let Some(left) = remaining.checked_sub(members.len()) else { break };
        remaining = left;
        enqueue(&members, &mut seen, &mut queue);
        related.push(CatalogType {
            name, library: root.library.clone(), library_id: root.library_id,
            priority: root.priority, enumeration: false, object_type: true, members,
        });
    }
    Ok(related)
}

impl BrowserResult {
    fn focus_member(&mut self, name: &str) -> Result<(), String> {
        let catalog = self
            .catalog_type
            .as_ref()
            .ok_or("No registered type was selected")?;
        self.message = catalog.member_detail(name).ok_or_else(|| {
            format!("Member {name} was not found in {}.{}", catalog.library, catalog.name)
        })?;
        Ok(())
    }
}

fn browser_query(text: &str, selected: bool) -> Result<(&str, Option<&str>), String> {
    if text.is_empty() && selected {
        return Ok((text, None));
    }
    let parts: Vec<_> = text.split('.').collect();
    if parts.iter().any(|name| name.is_empty()) || parts.len() > 3 {
        return Err(if selected {
            "Enter Type, Type.Member, or Library.Type.Member".into()
        } else {
            "Enter Type, Library.Type, or Library.Type.Member".into()
        });
    }
    if parts.len() == 3 || selected && parts.len() == 2 {
        let (type_query, member) = text.rsplit_once('.').unwrap();
        Ok((type_query, Some(member)))
    } else {
        Ok((text, None))
    }
}

fn reference_names_match(left: &str, right: &str) -> bool {
    left.eq_ignore_ascii_case(right)
        || (!left.is_ascii() || !right.is_ascii()) && left.to_lowercase() == right.to_lowercase()
}

// An explicit library qualifier wins over a type of the same name.
// Without a qualifier, resolve the type once in project order before
// looking for the member. A missing member must not change the library.
fn project_browser_query(
    text: &str,
    is_library: impl FnOnce(&str) -> bool,
) -> Result<(&str, Option<&str>), String> {
    let (path, member) = browser_query(text, false)?;
    if member.is_none()
        && let Some((name, item)) = path.split_once('.')
        && !is_library(name)
    {
        return Ok((name, Some(item)));
    }
    Ok((path, member))
}

fn selected_browser_query<'a>(
    text: &'a str,
    alias: Option<&str>,
) -> Result<(Option<&'a str>, &'a str, Option<&'a str>), String> {
    let (query, member) = browser_query(text, true)?;
    if let Some((library, name)) = query.split_once('.') {
        return match alias {
            Some(alias) if !reference_names_match(alias, library) => Err(format!(
                "Use the selected reference name {alias} in the qualifier"
            )),
            Some(_) => Ok((None, name, member)),
            None => Ok((Some(library), name, member)),
        };
    }
    if let Some(type_name) = member
        && alias.is_some_and(|alias| reference_names_match(alias, query))
    {
        return Ok((None, type_name, None));
    }
    Ok((None, query, member))
}

#[cfg(not(windows))]
pub(super) fn inspect_registered_types(
    bytes: &[u8],
    index: Option<usize>,
    type_name: &str,
) -> Result<BrowserResult, String> {
    let directory = read_directory(bytes)?;
    let parsed = ReferenceDirectory::read(&directory).ok_or("Invalid VBA reference records")?;
    browse_portable_enums(&portable_reference_enums(&parsed), index, type_name)
}

// A VBA enum constant can be used without its enum type. Preserve the
// enclosing type so the browser can still navigate to sibling constants.
fn enum_member_result(entry: &CatalogType, name: &str) -> Option<BrowserResult> {
    if !entry.enumeration { return None; }
    Some(BrowserResult {
        message: entry.member_detail(name)?,
        catalog_type: Some(entry.clone()),
        related: Vec::new(),
    })
}

// Resolve only metadata associated with the saved reference identity. Browsing a
// workbook must never use its supplied file paths to load an external library.
#[cfg(any(not(windows), test))]
fn browse_portable_enums(
    catalog: &[CatalogType],
    index: Option<usize>,
    query: &str,
) -> Result<BrowserResult, String> {
    let (library, name, member) = if let Some(index) = index {
        let selected = catalog.iter().find(|entry| entry.priority == index)
            .ok_or("No portable enum metadata for this reference")?;
        selected_browser_query(query, Some(&selected.library))?
    } else {
        let (path, member) = project_browser_query(query, |name| {
            catalog.iter().any(|entry| reference_names_match(&entry.library, name))
        })?;
        let (library, name) = path.split_once('.').map_or((None, path), |(lib, name)| (Some(lib), name));
        (library, name, member)
    };
    let entries = catalog.iter().filter(|entry| {
        index.is_none_or(|index| entry.priority == index)
            && library.is_none_or(|library| reference_names_match(library, &entry.library))
    });
    if name.is_empty() {
        let names = entries.map(|entry| format!("{}.{}", entry.library, entry.name)).collect::<Vec<_>>();
        return Ok(BrowserResult { related: Vec::new(), message: names.join("\n"), catalog_type: None });
    }
    let entry = entries
        .filter_map(|entry| {
            let exact = reference_names_match(name, &entry.name);
            let constant = member.is_none() && entry.enumeration
                && entry.members.iter().any(|item| reference_names_match(&item.name, name));
            (exact || constant).then_some((entry, exact))
        })
        .min_by_key(|(entry, exact)| (entry.priority, !exact))
        .ok_or_else(|| format!("No portable enum metadata for {query}"))?;
    let (entry, exact) = entry;
    if !exact {
        return enum_member_result(entry, name).ok_or_else(|| format!("Unknown enum member {name}"));
    }
    let mut message = format!("{}.{}", entry.library, entry.name);
    for item in &entry.members {
        message.push('\n');
        message.push_str(&item.detail);
    }
    let mut result = BrowserResult { related: Vec::new(), message, catalog_type: Some(entry.clone()) };
    if let Some(member) = member {
        result.focus_member(member)?;
    }
    Ok(result)
}

#[cfg(windows)]
pub(super) fn inspect_registered_types(
    bytes: &[u8],
    index: Option<usize>,
    type_name: &str,
) -> Result<BrowserResult, String> {
    let directory = read_directory(bytes)?;
    let parsed = ReferenceDirectory::read(&directory).ok_or("Invalid VBA reference records")?;
    let (mut result, member) = if let Some(index) = index {
        let reference = parsed
            .entries
            .get(index)
            .ok_or("Reference number is out of range")?;
        let library = reference
            .catalog_identity()
            .ok_or("This reference has no registered type library identifier")?;
        let alias = reference.name.as_deref().filter(|alias| !alias.is_empty());
        let (expected, type_name, member) = selected_browser_query(type_name, alias)?;
        let result = browse_registered_symbol(library, expected, alias, type_name, index, member.is_none())?
            .ok_or_else(|| format!("Type {type_name} was not found in the selected library"))?;
        (result, member)
    } else {
        // A nameless reference is not a wildcard qualifier. Only resolve
        // its registered name when a two-part browser query is ambiguous.
        let mut qualifier = false;
        if let Some((prefix, suffix)) = type_name.split_once('.')
            && !suffix.contains('.') && !prefix.is_empty() && !suffix.is_empty()
        {
            let entries = || parsed.entries.iter().filter(|entry| matches!(entry.kind, 0x0d | 0x2f));
            qualifier = entries().any(|entry| entry.name.as_deref()
                .is_some_and(|alias| reference_names_match(alias, prefix)));
            if !qualifier {
                for entry in entries().filter(|entry| entry.name.as_deref().is_none_or(str::is_empty)) {
                    let Some(id) = entry.catalog_identity() else { continue };
                    if entry.record.is_empty() && registered_windows::unregistered_host(&id) {
                        continue;
                    }
                    let name = registered_windows::registered_name(id)
                        .map_err(|error| format!("{}: {error}", entry.label()))?;
                    if reference_names_match(&name, prefix) {
                        qualifier = true;
                        break;
                    }
                }
            }
        }
        let (type_name, member) = project_browser_query(type_name, |_| qualifier)?;
        let result = find_registered_type(
            &parsed.entries,
            type_name,
            |library, expected, item, priority| {
                // 0..0 marks a synthetic Excel/VBA host entry, never an
                // explicitly saved reference. Preserve broken-reference
                // errors and explicit qualifiers for all real records.
                if !type_name.contains('.')
                    && parsed.entries[priority].record.is_empty()
                    && registered_windows::unregistered_host(&library)
                {
                    let catalog = portable_reference_enums(&parsed);
                    if let Some(entry) = catalog.iter().find(|entry| {
                        entry.priority == priority && reference_names_match(&entry.name, item)
                    }) {
                        return Ok(Some(BrowserResult {
                            message: entry.members.iter().map(|m| m.detail.as_str()).collect::<Vec<_>>().join("\n"),
                            catalog_type: Some(entry.clone()),
                            related: Vec::new(),
                        }));
                    }
                    return Ok(catalog.iter().filter(|entry| entry.priority == priority && member.is_none())
                        .find_map(|entry| enum_member_result(entry, item)));
                }
                browse_registered_symbol(
                    library,
                    expected,
                    parsed.entries[priority].name.as_deref(),
                    item,
                    priority,
                    member.is_none(),
                )
            },
        )?;
        (result, member)
    };
    if let Some(member) = member {
        result.focus_member(member)?;
    }
    follow_project_returns(&mut result, &parsed.entries, |index, name| {
        let reference = &parsed.entries[index];
        let Some(id) = reference.catalog_identity() else { return Ok(None) };
        let alias = reference.name.as_deref().filter(|s| !s.is_empty());
        inspect_registered_catalog(id, None, alias, name, index)
    })?;
    Ok(result)
}

// A return descriptor alone does not grant access to another library.
// Only the explicit browser action follows exact project references. Neither
// the workbook path nor a same-named interface may substitute for identity.
#[cfg(any(windows, test))]
fn follow_project_returns(
    browser: &mut BrowserResult, entries: &[Reference],
    mut inspect: impl FnMut(usize, &str) -> Result<Option<BrowserResult>, String>,
) -> Result<(), String> {
    use std::collections::{BTreeSet, VecDeque};
    let mut available = std::collections::BTreeMap::new();
    for (priority, entry) in entries.iter().enumerate() {
        let Some(id) = entry.catalog_identity() else { continue };
        let Ok(guid) = u128::from_str_radix(&id.guid[1..id.guid.len() - 1].replace('-', ""), 16) else { continue };
        available.entry((guid, id.major, id.minor, id.lcid)).or_insert(priority);
    }
    let key = |id: CatalogLibraryId| (id.guid, id.major, id.minor, id.lcid);
    let mut queue = VecDeque::new();
    let mut seen = BTreeSet::new();
    let mut remaining = 8192usize;
    // Repeated return types (including unresolved ones) must not consume
    // the lookup allowance or crowd later members out of the queue.
    let mut scheduled = BTreeSet::new();
    let mut enqueue = |item: &CatalogType, queue: &mut VecDeque<CatalogReturn>| {
        for result in item.members.iter().filter_map(|m| m.result.as_ref()) {
            if queue.len() >= 128 { break; }
            if result.library_id != item.library_id && available.contains_key(&key(result.library_id))
                && scheduled.insert((key(result.library_id), result.name.to_lowercase()))
            {
                queue.push_back(result.clone());
            }
        }
    };
    for item in browser.catalog_type.iter().chain(&browser.related) {
        seen.insert((key(item.library_id), item.name.to_lowercase()));
        remaining = remaining.saturating_sub(item.members.len());
        enqueue(item, &mut queue);
    }
    let mut loaded = 0;
    while let Some(target) = queue.pop_front() {
        if loaded >= 16 || seen.len() >= 128 || remaining == 0 { break; }
        let identity = key(target.library_id);
        let name = target.name.to_lowercase();
        if seen.contains(&(identity, name.clone())) { continue; }
        let index = available[&identity];
        loaded += 1;
        let Some(found) = inspect(index, &target.name)? else { continue };
        let Some(root) = found.catalog_type else { continue };
        if !root.object_type || root.library_id != target.library_id || root.name.to_lowercase() != name {
            continue;
        }
        for item in std::iter::once(root).chain(found.related) {
            if seen.len() >= 128 || item.members.len() > remaining { break; }
            if item.library_id != target.library_id || !item.object_type
                || !seen.insert((identity, item.name.to_lowercase())) { continue; }
            remaining -= item.members.len();
            enqueue(&item, &mut queue);
            browser.related.push(item);
        }
    }
    Ok(())
}

#[cfg(windows)]
fn browse_registered_symbol(
    library: LibraryId<'_>,
    expected: Option<&str>,
    alias: Option<&str>,
    name: &str,
    priority: usize,
    allow_constant: bool,
) -> Result<Option<BrowserResult>, String> {
    let found = inspect_registered_catalog(library, expected, alias, name, priority)?;
    if found.is_some() || !allow_constant || name.is_empty() {
        return Ok(found);
    }
    // Only an explicit browser query may search enum values. Resolving a
    // return type must never bind to a constant with the same name.
    let catalog = registered_windows::enum_catalog(library, alias, priority)?;
    Ok(catalog.iter()
        .filter(|ty| expected.is_none_or(|lib| reference_names_match(&ty.library, lib)))
        .find_map(|ty| enum_member_result(ty, name)))
}

#[cfg(windows)]
fn inspect_registered_catalog(
    library: LibraryId<'_>,
    expected: Option<&str>,
    alias: Option<&str>,
    item: &str,
    priority: usize,
) -> Result<Option<BrowserResult>, String> {
    let mut result = registered_windows::inspect_matching(library, expected, item, priority)?;
    if let (Some(browser), Some(alias)) = (&mut result, alias) {
        for target in browser.catalog_type.iter_mut().chain(&mut browser.related) {
            target.library = alias.into();
        }
    }
    Ok(result)
}

#[cfg(any(windows, test))]
fn find_registered_type<T>(
    entries: &[Reference],
    query: &str,
    mut lookup: impl FnMut(LibraryId<'_>, Option<&str>, &str, usize) -> Result<Option<T>, String>,
) -> Result<T, String> {
    let (library_name, type_name) = match query.split_once('.') {
        Some((library, item)) if !library.is_empty() && !item.contains('.') => {
            (Some(library), item)
        }
        Some(_) => return Err("Enter a type name or Library.Type".into()),
        None => (None, query),
    };
    if type_name.is_empty() {
        return Err("Enter a reference number to browse or a type name to find".into());
    }
    for (priority, reference) in entries.iter().enumerate() {
        if !matches!(reference.kind, 0x0d | 0x2f) {
            continue;
        }
        let check_library_name = match (
            library_name,
            reference.name.as_deref().filter(|name| !name.is_empty()),
        ) {
            (Some(name), Some(recorded)) if !reference_names_match(name, recorded) => continue,
            (Some(name), None) => Some(name),
            _ => None,
        };
        let Some(library) = reference.catalog_identity() else {
            if reference.kind == 0x2f {
                continue;
            }
            return Err(format!(
                "Invalid registered type library: {}",
                reference.label()
            ));
        };
        let matched = lookup(library, check_library_name, type_name, priority)
            .map_err(|error| format!("{}: {error}", reference.label()))?;
        if let Some(matched) = matched {
            return Ok(matched);
        }
    }
    Err(format!(
        "Type {query} was not found in the registered project references"
    ))
}

/// Built-in enum metadata is available when its library is referenced,
/// including on systems without a Windows type-library registry.
pub(super) fn startup_reference_enums(bytes: &[u8]) -> Vec<CatalogType> {
    let Ok(directory) = read_directory(bytes) else { return Vec::new() };
    let Some(parsed) = ReferenceDirectory::read(&directory) else { return Vec::new() };
    let mut result = portable_reference_enums(&parsed);
    #[cfg(windows)]
    for (priority, reference) in parsed.entries.iter().enumerate() {
        let Some(id) = reference.catalog_identity() else {
            continue;
        };
        // These libraries are recognized by identity. Workbook paths never reach OLE.
        let default_name = match id.guid.to_ascii_lowercase().as_str() {
            "{00020813-0000-0000-c000-000000000046}" if id.major == 1 => "Excel",
            "{2df8d04c-5bfa-101b-bde5-00aa0044de52}" if id.major == 2 => "Office",
            "{420b2830-e718-11cf-893d-00a0c9054228}" if id.major == 1 => "Scripting",
            "{0d452ee1-e08f-101a-852e-02608c4d0bb4}" if id.major == 2 => "MSForms",
            MSXML6_GUID if id.major == 6 && id.minor == 0 => "MSXML2",
            _ if ado::library_guid(&id).is_some() => "ADODB",
            _ => continue,
        };
        if let Ok(registered) = registered_windows::enum_catalog(
            id,
            reference
                .name
                .as_deref()
                .filter(|name| !name.is_empty())
                .or(Some(default_name)),
            priority,
        ) {
            merge_registered_enums(&mut result, registered);
        }
    }
    result.sort_by_key(|entry| entry.priority);
    result
}

#[cfg(any(windows, test))]
fn merge_registered_enums(catalog: &mut Vec<CatalogType>, registered: Vec<CatalogType>) {
    for entry in registered {
        if let Some(builtin) = catalog.iter_mut().find(|builtin| {
            builtin.priority == entry.priority && builtin.name.eq_ignore_ascii_case(&entry.name)
        }) {
            for member in entry.members {
                if !builtin
                    .members
                    .iter()
                    .any(|existing| existing.name.eq_ignore_ascii_case(&member.name))
                {
                    builtin.members.push(member);
                }
            }
        } else {
            catalog.push(entry);
        }
    }
}

type Enumerations = &'static [(&'static str, &'static [(&'static str, i32)])];

// Scripting Runtime constants are metadata. Resolving them never loads scrrun.dll.
const SCRIPTING_ENUMS: Enumerations = &[
    ("IOMode", &[("ForReading", 1), ("ForWriting", 2), ("ForAppending", 8)]),
    ("CompareMethod", &[("BinaryCompare", 0), ("TextCompare", 1), ("DatabaseCompare", 2)]),
    ("Tristate", &[
        ("TristateUseDefault", -2), ("TristateMixed", -2),
        ("TristateTrue", -1), ("TristateFalse", 0),
    ]),
    ("FileAttribute", &[
        ("Normal", 0), ("ReadOnly", 1), ("Hidden", 2), ("System", 4), ("Volume", 8),
        ("Directory", 16), ("Archive", 32), ("Alias", 1024), ("Compressed", 2048),
    ]),
    ("SpecialFolderConst", &[("WindowsFolder", 0), ("SystemFolder", 1), ("TemporaryFolder", 2)]),
    ("DriveTypeConst", &[
        ("UnknownType", 0), ("Removable", 1), ("Fixed", 2),
        ("Remote", 3), ("CDRom", 4), ("RamDisk", 5),
    ]),
    ("StandardStreamTypes", &[("StdIn", 0), ("StdOut", 1), ("StdErr", 2)]),
];

const STDOLE_GUID: &str = "{00020430-0000-0000-c000-000000000046}";
const STDOLE_ENUMS: Enumerations = &[
    ("LoadPictureConstants", &[("Default", 0), ("Monochrome", 1), ("VgaColor", 2), ("Color", 4)]),
    ("OLE_TRISTATE", &[("Unchecked", 0), ("Checked", 1), ("Gray", 2)]),
];

const MSXML6_GUID: &str = "{f5078f18-c551-11d3-89b9-0000f81fe221}";
const XML_ENUMS: Enumerations = &[
    ("DOMNodeType", &[
        ("NODE_INVALID", 0), ("NODE_ELEMENT", 1), ("NODE_ATTRIBUTE", 2),
        ("NODE_TEXT", 3), ("NODE_CDATA_SECTION", 4), ("NODE_ENTITY_REFERENCE", 5),
        ("NODE_ENTITY", 6), ("NODE_PROCESSING_INSTRUCTION", 7), ("NODE_COMMENT", 8),
        ("NODE_DOCUMENT", 9), ("NODE_DOCUMENT_TYPE", 10), ("NODE_DOCUMENT_FRAGMENT", 11),
        ("NODE_NOTATION", 12),
    ]),
];

// RefEdit.DLL's type library is distinct from the RefEdit.Ctrl site CLSID.
const REFEDIT_LIBRARY_GUID: &str = "{00024517-0000-0000-c000-000000000046}";
const FORMS_LIBRARY_GUID: &str = "{0d452ee1-e08f-101a-852e-02608c4d0bb4}";

fn portable_reference_enums(parsed: &ReferenceDirectory) -> Vec<CatalogType> {
    let mut result = Vec::new();
    for (priority, reference) in parsed.entries.iter().enumerate() {
        let Some(id) = reference.catalog_identity() else { continue };
        let (guid, library, enums): (u128, &str, Enumerations) =
            match (reference.kind, id.guid.to_ascii_lowercase().as_str(), id.major) {
                (0x0d, "{2df8d04c-5bfa-101b-bde5-00aa0044de52}", 2) => (
                    0x2df8d04c_5bfa_101b_bde5_00aa0044de52, "Office", OFFICE_ENUMS,
                ),
                (0x0d, "{00020813-0000-0000-c000-000000000046}", 1) => (
                    0x00020813_0000_0000_c000_000000000046,
                    "Excel",
                    EXCEL_ENUMS,
                ),
                (0x0d | 0x2f, FORMS_LIBRARY_GUID, 2) => (
                    0x0d452ee1_e08f_101a_852e_02608c4d0bb4,
                    "MSForms",
                    FORMS_ENUMS,
                ),
                (0x0d, "{420b2830-e718-11cf-893d-00a0c9054228}", 1) => (
                    0x420b2830_e718_11cf_893d_00a0c9054228, "Scripting", SCRIPTING_ENUMS,
                ),
                (0x0d, STDOLE_GUID, 2) if id.minor == 0 => (
                    0x00020430_0000_0000_c000_000000000046, "stdole", STDOLE_ENUMS,
                ),
                (0x0d, MSXML6_GUID, 6) if id.minor == 0 => (
                    0xf5078f18_c551_11d3_89b9_0000f81fe221, "MSXML2", XML_ENUMS,
                ),
                (0x0d, _, _) => {
                    let Some(guid) = ado::library_guid(&id) else { continue };
                    (guid, "ADODB", ado::ENUMS)
                }
                _ => continue,
            };
        let library = reference.name.as_deref().filter(|name| !name.is_empty()).unwrap_or(library);
        for &(name, entries) in enums {
            result.push(CatalogType {
                library: library.into(),
                library_id: CatalogLibraryId { guid, major: id.major, minor: id.minor, lcid: id.lcid },
                name: name.into(),
                priority,
                enumeration: true,
                object_type: false,
                members: entries.iter().map(|&(name, value)| CatalogMember {
                    name: name.into(),
                    detail: format!("Const {name} As Long = {value}"),
                    kind: lsp_types::CompletionItemKind::ENUM_MEMBER,
                    result: None,
                    enum_value: Some(value),
                }).collect(),
            });
        }
    }
    result
}

pub(crate) fn portable_excel_enum_member(enumeration: &str, member: &str) -> Option<i32> {
    let (_, members) = EXCEL_ENUMS
        .iter()
        .find(|(name, _)| name.eq_ignore_ascii_case(enumeration))?;
    members
        .iter()
        .find(|(name, _)| name.eq_ignore_ascii_case(member))
        .map(|(_, value)| *value)
}

pub(crate) fn portable_office_enum_constant(name: &str) -> Option<i32> {
    let (enumeration, member) = name
        .split_once('.')
        .map_or((None, name), |(enumeration, member)| (Some(enumeration), member));
    OFFICE_ENUMS
        .iter()
        .filter(|(name, _)| enumeration.is_none_or(|enumeration| name.eq_ignore_ascii_case(enumeration)))
        .flat_map(|(_, members)| *members)
        .find_map(|(name, value)| name.eq_ignore_ascii_case(member).then_some(*value))
}

const EXCEL_ENUMS: Enumerations = &[
    // Numeric identifiers from the Excel object library. Use one catalogue for
    // qualified constants, the portable object browser and member completion.
    ("XlDeleteShiftDirection", &[("xlShiftToLeft", -4159), ("xlShiftUp", -4162)]),
    ("XlInsertShiftDirection", &[("xlShiftDown", -4121), ("xlShiftToRight", -4161)]),
    ("XlInsertFormatOrigin", &[("xlFormatFromLeftOrAbove", 0), ("xlFormatFromRightOrBelow", 1)]),
    ("XlSortOrder", &[("xlAscending", 1), ("xlDescending", 2), ("xlManual", -4135)]),
    ("XlSortMethod", &[("xlPinYin", 1), ("xlStroke", 2)]),
    ("XlSortOrientation", &[("xlSortColumns", 1), ("xlSortRows", 2)]),
    ("XlSortDataOption", &[("xlSortNormal", 0), ("xlSortTextAsNumbers", 1)]),
    ("XlSortOn", &[
        ("xlSortOnValues", 0), ("xlSortOnCellColor", 1),
        ("xlSortOnFontColor", 2), ("xlSortOnIcon", 3),
    ]),
    ("XlYesNoGuess", &[("xlGuess", 0), ("xlNo", 2), ("xlYes", 1)]),
    ("Constants", &[
        ("xl3DBar", -4099),
        ("xl3DEffects1", 13),
        ("xl3DEffects2", 14),
        ("xl3DSurface", -4103),
        ("xlAbove", 0),
        ("xlAccounting1", 4),
        ("xlAccounting2", 5),
        ("xlAccounting4", 17),
        ("xlAdd", 2),
        ("xlAll", -4104),
        ("xlAccounting3", 6),
        ("xlAllExceptBorders", 7),
        ("xlAutomatic", -4105),
        ("xlBar", 2),
        ("xlBelow", 1),
        ("xlBidi", -5000),
        ("xlBidiCalendar", 3),
        ("xlBoth", 1),
        ("xlBottom", -4107),
        ("xlCascade", 7),
        ("xlCenter", -4108),
        ("xlCenterAcrossSelection", 7),
        ("xlChart4", 2),
        ("xlChartSeries", 17),
        ("xlChartShort", 6),
        ("xlChartTitles", 18),
        ("xlChecker", 9),
        ("xlCircle", 8),
        ("xlClassic1", 1),
        ("xlClassic2", 2),
        ("xlClassic3", 3),
        ("xlClosed", 3),
        ("xlColor1", 7),
        ("xlColor2", 8),
        ("xlColor3", 9),
        ("xlColumn", 3),
        ("xlCombination", -4111),
        ("xlComplete", 4),
        ("xlConstants", 2),
        ("xlContents", 2),
        ("xlContext", -5002),
        ("xlCorner", 2),
        ("xlCrissCross", 16),
        ("xlCross", 4),
        ("xlCustom", -4114),
        ("xlDebugCodePane", 13),
        ("xlDefaultAutoFormat", -1),
        ("xlDesktop", 9),
        ("xlDiamond", 2),
        ("xlDirect", 1),
        ("xlDistributed", -4117),
        ("xlDivide", 5),
        ("xlDoubleAccounting", 5),
        ("xlDoubleClosed", 5),
        ("xlDoubleOpen", 4),
        ("xlDoubleQuote", 1),
        ("xlDrawingObject", 14),
        ("xlEntireChart", 20),
        ("xlExcelMenus", 1),
        ("xlExtended", 3),
        ("xlFill", 5),
        ("xlFirst", 0),
        ("xlFixedValue", 1),
        ("xlFloating", 5),
        ("xlFormats", -4122),
        ("xlFormula", 5),
        ("xlFullScript", 1),
        ("xlGeneral", 1),
        ("xlGray16", 17),
        ("xlGray25", -4124),
        ("xlGray50", -4125),
        ("xlGray75", -4126),
        ("xlGray8", 18),
        ("xlGregorian", 2),
        ("xlGrid", 15),
        ("xlGridline", 22),
        ("xlHigh", -4127),
        ("xlHindiNumerals", 3),
        ("xlIcons", 1),
        ("xlImmediatePane", 12),
        ("xlInside", 2),
        ("xlInteger", 2),
        ("xlJustify", -4130),
        ("xlLast", 1),
        ("xlLastCell", 11),
        ("xlLatin", -5001),
        ("xlLeft", -4131),
        ("xlLeftToRight", 2),
        ("xlLightDown", 13),
        ("xlLightHorizontal", 11),
        ("xlLightUp", 14),
        ("xlLightVertical", 12),
        ("xlList1", 10),
        ("xlList2", 11),
        ("xlList3", 12),
        ("xlLocalFormat1", 15),
        ("xlLocalFormat2", 16),
        ("xlLogicalCursor", 1),
        ("xlLong", 3),
        ("xlLotusHelp", 2),
        ("xlLow", -4134),
        ("xlLTR", -5003),
        ("xlMacrosheetCell", 7),
        ("xlManual", -4135),
        ("xlMaximum", 2),
        ("xlMinimum", 4),
        ("xlMinusValues", 3),
        ("xlMixed", 2),
        ("xlMixedAuthorizedScript", 4),
        ("xlMixedScript", 3),
        ("xlModule", -4141),
        ("xlMultiply", 4),
        ("xlNarrow", 1),
        ("xlNextToAxis", 4),
        ("xlNoDocuments", 3),
        ("xlNone", -4142),
        ("xlNotes", -4144),
        ("xlOff", -4146),
        ("xlOn", 1),
        ("xlOpaque", 3),
        ("xlOpen", 2),
        ("xlOutside", 3),
        ("xlPartial", 3),
        ("xlPartialScript", 2),
        ("xlPercent", 2),
        ("xlPlus", 9),
        ("xlPlusValues", 2),
        ("xlReference", 4),
        ("xlRight", -4152),
        ("xlRTL", -5004),
        ("xlScale", 3),
        ("xlSemiautomatic", 2),
        ("xlSemiGray75", 10),
        ("xlShort", 1),
        ("xlShowLabel", 4),
        ("xlShowLabelAndPercent", 5),
        ("xlShowPercent", 3),
        ("xlShowValue", 2),
        ("xlSimple", -4154),
        ("xlSingle", 2),
        ("xlSingleAccounting", 4),
        ("xlSingleQuote", 2),
        ("xlSolid", 1),
        ("xlSquare", 1),
        ("xlStar", 5),
        ("xlStError", 4),
        ("xlStrict", 2),
        ("xlSubtract", 3),
        ("xlSystem", 1),
        ("xlTextBox", 16),
        ("xlTiled", 1),
        ("xlTitleBar", 8),
        ("xlToolbar", 1),
        ("xlToolbarButton", 2),
        ("xlTop", -4160),
        ("xlTopToBottom", 1),
        ("xlTransparent", 2),
        ("xlTriangle", 3),
        ("xlVeryHidden", 2),
        ("xlVisible", 12),
        ("xlVisualCursor", 2),
        ("xlWatchPane", 11),
        ("xlWide", 3),
        ("xlWorkbookTab", 6),
        ("xlWorksheet4", 1),
        ("xlWorksheetCell", 3),
        ("xlWorksheetShort", 5),
    ]),
    ("XlLineStyle", &[
        ("xlContinuous", 1),
        ("xlDash", -4115),
        ("xlDashDot", 4),
        ("xlDashDotDot", 5),
        ("xlDot", -4118),
        ("xlDouble", -4119),
        ("xlLineStyleNone", -4142),
        ("xlSlantDashDot", 13),
    ]),
    ("XlHAlign", &[
        ("xlHAlignCenter", -4108),
        ("xlHAlignCenterAcrossSelection", 7),
        ("xlHAlignDistributed", -4117),
        ("xlHAlignFill", 5),
        ("xlHAlignGeneral", 1),
        ("xlHAlignJustify", -4130),
        ("xlHAlignLeft", -4131),
        ("xlHAlignRight", -4152),
    ]),
    ("XlVAlign", &[
        ("xlVAlignBottom", -4107),
        ("xlVAlignCenter", -4108),
        ("xlVAlignDistributed", -4117),
        ("xlVAlignJustify", -4130),
        ("xlVAlignTop", -4160),
    ]),
    ("XlOrientation", &[
        ("xlDownward", -4170),
        ("xlHorizontal", -4128),
        ("xlUpward", -4171),
        ("xlVertical", -4166),
    ]),
    ("XlUnderlineStyle", &[
        ("xlUnderlineStyleDouble", -4119),
        ("xlUnderlineStyleDoubleAccounting", 5),
        ("xlUnderlineStyleNone", -4142),
        ("xlUnderlineStyleSingle", 2),
        ("xlUnderlineStyleSingleAccounting", 4),
    ]),
    ("XlPattern", &[
        ("xlPatternAutomatic", -4105),
        ("xlPatternChecker", 9),
        ("xlPatternCrissCross", 16),
        ("xlPatternDown", -4121),
        ("xlPatternGray16", 17),
        ("xlPatternGray25", -4124),
        ("xlPatternGray50", -4125),
        ("xlPatternGray75", -4126),
        ("xlPatternGray8", 18),
        ("xlPatternGrid", 15),
        ("xlPatternHorizontal", -4128),
        ("xlPatternLightDown", 13),
        ("xlPatternLightHorizontal", 11),
        ("xlPatternLightUp", 14),
        ("xlPatternLightVertical", 12),
        ("xlPatternNone", -4142),
        ("xlPatternSemiGray75", 10),
        ("xlPatternSolid", 1),
        ("xlPatternUp", -4162),
        ("xlPatternVertical", -4166),
    ]),
    ("XlApplicationInternational", crate::vba_host::international::SETTINGS),
    ("XlSheetVisibility", &[("xlSheetHidden", 0), ("xlSheetVeryHidden", 2), ("xlSheetVisible", -1)]),
    ("XlCalculationState", &[
        ("xlDone", 0), ("xlCalculating", 1), ("xlPending", 2),
    ]),
    ("XlCalculation", &[
        ("xlCalculationAutomatic", -4105), ("xlCalculationManual", -4135),
        ("xlCalculationSemiautomatic", 2),
    ]),
    ("XlReferenceStyle", &[("xlA1", 1), ("xlR1C1", -4150)]),
    (
        "XlChartType",
        &[
            ("xl3DArea", -4098),
            ("xl3DAreaStacked", 78),
            ("xl3DAreaStacked100", 79),
            ("xl3DBarClustered", 60),
            ("xl3DBarStacked", 61),
            ("xl3DBarStacked100", 62),
            ("xl3DColumn", -4100),
            ("xl3DColumnClustered", 54),
            ("xl3DColumnStacked", 55),
            ("xl3DColumnStacked100", 56),
            ("xl3DLine", -4101),
            ("xl3DPie", -4102),
            ("xl3DPieExploded", 70),
            ("xlArea", 1),
            ("xlAreaEx", 135),
            ("xlAreaStacked", 76),
            ("xlAreaStacked100", 77),
            ("xlAreaStacked100Ex", 137),
            ("xlAreaStackedEx", 136),
            ("xlBarClustered", 57),
            ("xlBarClusteredEx", 132),
            ("xlBarOfPie", 71),
            ("xlBarStacked", 58),
            ("xlBarStacked100", 59),
            ("xlBarStacked100Ex", 134),
            ("xlBarStackedEx", 133),
            ("xlBoxwhisker", 121),
            ("xlBubble", 15),
            ("xlBubble3DEffect", 87),
            ("xlBubbleEx", 139),
            ("xlColumnClustered", 51),
            ("xlColumnClusteredEx", 124),
            ("xlColumnStacked", 52),
            ("xlColumnStacked100", 53),
            ("xlColumnStacked100Ex", 126),
            ("xlColumnStackedEx", 125),
            ("xlCombo", -4152),
            ("xlComboAreaStackedColumnClustered", 115),
            ("xlComboColumnClusteredLine", 113),
            ("xlComboColumnClusteredLineSecondaryAxis", 114),
            ("xlConeBarClustered", 102),
            ("xlConeBarStacked", 103),
            ("xlConeBarStacked100", 104),
            ("xlConeCol", 105),
            ("xlConeColClustered", 99),
            ("xlConeColStacked", 100),
            ("xlConeColStacked100", 101),
            ("xlCylinderBarClustered", 95),
            ("xlCylinderBarStacked", 96),
            ("xlCylinderBarStacked100", 97),
            ("xlCylinderCol", 98),
            ("xlCylinderColClustered", 92),
            ("xlCylinderColStacked", 93),
            ("xlCylinderColStacked100", 94),
            ("xlDoughnut", -4120),
            ("xlDoughnutEx", 131),
            ("xlDoughnutExploded", 80),
            ("xlFunnel", 123),
            ("xlHistogram", 118),
            ("xlLine", 4),
            ("xlLineEx", 127),
            ("xlLineMarkers", 65),
            ("xlLineMarkersStacked", 66),
            ("xlLineMarkersStacked100", 67),
            ("xlLineStacked", 63),
            ("xlLineStacked100", 64),
            ("xlLineStacked100Ex", 129),
            ("xlLineStackedEx", 128),
            ("xlOtherCombinations", 116),
            ("xlPareto", 122),
            ("xlPie", 5),
            ("xlPieEx", 130),
            ("xlPieExploded", 69),
            ("xlPieOfPie", 68),
            ("xlPyramidBarClustered", 109),
            ("xlPyramidBarStacked", 110),
            ("xlPyramidBarStacked100", 111),
            ("xlPyramidCol", 112),
            ("xlPyramidColClustered", 106),
            ("xlPyramidColStacked", 107),
            ("xlPyramidColStacked100", 108),
            ("xlRadar", -4151),
            ("xlRadarFilled", 82),
            ("xlRadarMarkers", 81),
            ("xlRegionMap", 140),
            ("xlStockHLC", 88),
            ("xlStockOHLC", 89),
            ("xlStockVHLC", 90),
            ("xlStockVOHLC", 91),
            ("xlSuggestedChart", -2),
            ("xlSunburst", 120),
            ("xlSurface", 83),
            ("xlSurfaceTopView", 85),
            ("xlSurfaceTopViewWireframe", 86),
            ("xlSurfaceWireframe", 84),
            ("xlTreemap", 117),
            ("xlWaterfall", 119),
            ("xlXYScatter", -4169),
            ("xlXYScatterEx", 138),
            ("xlXYScatterLines", 74),
            ("xlXYScatterLinesNoMarkers", 75),
            ("xlXYScatterSmooth", 72),
            ("xlXYScatterSmoothNoMarkers", 73),
        ],
    ),
    ("XlAxisGroup", &[("xlPrimary", 1), ("xlSecondary", 2)]),
    ("XlMarkerStyle", &[
        ("xlMarkerStyleAutomatic", -4105), ("xlMarkerStyleCircle", 8),
        ("xlMarkerStyleDash", -4115), ("xlMarkerStyleDiamond", 2),
        ("xlMarkerStyleDot", -4118), ("xlMarkerStyleNone", -4142),
        ("xlMarkerStylePicture", -4147), ("xlMarkerStylePlus", 9),
        ("xlMarkerStyleSquare", 1), ("xlMarkerStyleStar", 5),
        ("xlMarkerStyleTriangle", 3), ("xlMarkerStyleX", -4168),
    ]),
    ("XlSummaryRow", &[("xlSummaryAbove", 0), ("xlSummaryBelow", 1), ("xlAbove", 0), ("xlBelow", 1)]),
    ("XlSummaryColumn", &[("xlSummaryOnLeft", -4131), ("xlSummaryOnRight", -4152), ("xlLeft", -4131), ("xlRight", -4152)]),
    (
        "XlAxisType",
        &[("xlCategory", 1), ("xlValue", 2), ("xlSeriesAxis", 3)],
    ),
    (
        "XlAxisCrosses",
        &[
            ("xlAxisCrossesAutomatic", -4105),
            ("xlAxisCrossesCustom", -4114),
            ("xlAxisCrossesMaximum", 2),
            ("xlAxisCrossesMinimum", 4),
        ],
    ),
    (
        "XlScaleType",
        &[("xlScaleLinear", -4132), ("xlScaleLogarithmic", -4133)],
    ),
    ("XlPlacement", &[("xlFreeFloating", 3), ("xlMove", 2), ("xlMoveAndSize", 1)]),
    ("XlFindLookIn", &[
        ("xlComments", -4144), ("xlCommentsThreaded", -4184),
        ("xlFormulas", -4123), ("xlValues", -4163),
    ]),
    ("XlLookAt", &[("xlWhole", 1), ("xlPart", 2)]),
    ("XlSearchOrder", &[("xlByRows", 1), ("xlByColumns", 2)]),
    (
        "XlAutoFilterOperator",
        &[
            ("xlAnd", 1),
            ("xlOr", 2),
            ("xlTop10Items", 3),
            ("xlBottom10Items", 4),
            ("xlTop10Percent", 5),
            ("xlBottom10Percent", 6),
            ("xlFilterValues", 7),
            ("xlFilterCellColor", 8),
            ("xlFilterFontColor", 9),
            ("xlFilterIcon", 10),
            ("xlFilterDynamic", 11),
        ],
    ),
    (
        "XlCellType",
        &[
            ("xlCellTypeAllFormatConditions", -4172),
            ("xlCellTypeAllValidation", -4174),
            ("xlCellTypeBlanks", 4),
            ("xlCellTypeComments", -4144),
            ("xlCellTypeConstants", 2),
            ("xlCellTypeFormulas", -4123),
            ("xlCellTypeLastCell", 11),
            ("xlCellTypeSameFormatConditions", -4173),
            ("xlCellTypeSameValidation", -4175),
            ("xlCellTypeVisible", 12),
        ],
    ),
    (
        "XlSpecialCellsValue",
        &[
            ("xlNumbers", 1),
            ("xlTextValues", 2),
            ("xlLogical", 4),
            ("xlErrors", 16),
        ],
    ),
    (
        "XlPasteType",
        &[
            ("xlPasteAll", -4104),
            ("xlPasteAllExceptBorders", 7),
            ("xlPasteAllMergingConditionalFormats", 14),
            ("xlPasteAllUsingSourceTheme", 13),
            ("xlPasteColumnWidths", 8),
            ("xlPasteComments", -4144),
            ("xlPasteFormats", -4122),
            ("xlPasteFormulas", -4123),
            ("xlPasteFormulasAndNumberFormats", 11),
            ("xlPasteValidation", 6),
            ("xlPasteValues", -4163),
            ("xlPasteValuesAndNumberFormats", 12),
        ],
    ),
    (
        "XlPasteSpecialOperation",
        &[
            ("xlPasteSpecialOperationNone", -4142),
            ("xlPasteSpecialOperationAdd", 2),
            ("xlPasteSpecialOperationSubtract", 3),
            ("xlPasteSpecialOperationMultiply", 4),
            ("xlPasteSpecialOperationDivide", 5),
        ],
    ),
    ("XlSearchDirection", &[("xlNext", 1), ("xlPrevious", 2)]),
    ("XlLink", &[("xlExcelLinks", 1), ("xlOLELinks", 2), ("xlPublishers", 5), ("xlSubscribers", 6)]),
    ("XlLinkType", &[("xlLinkTypeExcelLinks", 1), ("xlLinkTypeOLELinks", 2)]),
    ("XlColorIndex", &[("xlColorIndexAutomatic", -4105), ("xlColorIndexNone", -4142)]),
    ("XlBordersIndex", &[
        ("xlDiagonalDown", 5), ("xlDiagonalUp", 6), ("xlEdgeLeft", 7), ("xlEdgeTop", 8),
        ("xlEdgeBottom", 9), ("xlEdgeRight", 10), ("xlInsideVertical", 11), ("xlInsideHorizontal", 12),
    ]),
    ("XlBorderWeight", &[("xlHairline", 1), ("xlThin", 2), ("xlMedium", -4138), ("xlThick", 4)]),
    ("XlThemeColor", &[
        ("xlThemeColorDark1", 1), ("xlThemeColorLight1", 2), ("xlThemeColorDark2", 3), ("xlThemeColorLight2", 4),
        ("xlThemeColorAccent1", 5), ("xlThemeColorAccent2", 6), ("xlThemeColorAccent3", 7), ("xlThemeColorAccent4", 8),
        ("xlThemeColorAccent5", 9), ("xlThemeColorAccent6", 10), ("xlThemeColorHyperlink", 11), ("xlThemeColorFollowedHyperlink", 12),
    ]),
    ("XlDataLabelsType", &[
        ("xlDataLabelsShowNone", -4142), ("xlDataLabelsShowValue", 2), ("xlDataLabelsShowPercent", 3),
        ("xlDataLabelsShowLabel", 4), ("xlDataLabelsShowLabelAndPercent", 5), ("xlDataLabelsShowBubbleSizes", 6),
    ]),
    ("XlConsolidationFunction", &[
        ("xlAverage", -4106), ("xlCount", -4112), ("xlCountNums", -4113),
        ("xlDistinctCount", 11), ("xlMax", -4136), ("xlMin", -4139),
        ("xlProduct", -4149), ("xlStDev", -4155), ("xlStDevP", -4156),
        ("xlSum", -4157), ("xlUnknown", 1000), ("xlVar", -4164), ("xlVarP", -4165),
    ]),
    ("XlPageOrientation", &[("xlPortrait", 1), ("xlLandscape", 2)]),
    ("XlPaperSize", crate::vba_host::PAPER_SIZE_ENUM),
    ("XlOrder", &[("xlDownThenOver", 1), ("xlOverThenDown", 2)]),
    ("XlPageBreak", &[
        ("xlPageBreakAutomatic", -4105), ("xlPageBreakManual", -4135),
        ("xlPageBreakNone", -4142),
    ]),
    ("XlPrintErrors", &[
        ("xlPrintErrorsDisplayed", 0), ("xlPrintErrorsBlank", 1),
        ("xlPrintErrorsDash", 2), ("xlPrintErrorsNA", 3),
    ]),
];

pub(super) const PICTURE_POSITIONS: &[(&str, i32)] = &[
    ("fmPicturePositionLeftTop", 0), ("fmPicturePositionLeftCenter", 1),
    ("fmPicturePositionLeftBottom", 2), ("fmPicturePositionRightTop", 3),
    ("fmPicturePositionRightCenter", 4), ("fmPicturePositionRightBottom", 5),
    ("fmPicturePositionAboveLeft", 6), ("fmPicturePositionAboveCenter", 7),
    ("fmPicturePositionAboveRight", 8), ("fmPicturePositionBelowLeft", 9),
    ("fmPicturePositionBelowCenter", 10), ("fmPicturePositionBelowRight", 11),
    ("fmPicturePositionCenter", 12),
];

const FORMS_ENUMS: Enumerations = &[
    ("fmBackStyle", &[("fmBackStyleTransparent", 0), ("fmBackStyleOpaque", 1)]),
    ("fmBorderStyle", &[("fmBorderStyleNone", 0), ("fmBorderStyleSingle", 1)]),
    ("fmSpecialEffect", &[
        ("fmSpecialEffectFlat", 0), ("fmSpecialEffectRaised", 1),
        ("fmSpecialEffectSunken", 2), ("fmSpecialEffectEtched", 3),
        ("fmSpecialEffectBump", 6),
    ]),
    ("fmOrientation", &[
        ("fmOrientationAuto", -1), ("fmOrientationVertical", 0),
        ("fmOrientationHorizontal", 1),
    ]),
    ("fmStyle", &[("fmStyleDropDownCombo", 0), ("fmStyleDropDownList", 2)]),
    ("fmShowDropButtonWhen", &[
        ("fmShowDropButtonWhenNever", 0), ("fmShowDropButtonWhenFocus", 1),
        ("fmShowDropButtonWhenAlways", 2),
    ]),
    ("fmDropButtonStyle", &[
        ("fmDropButtonStylePlain", 0), ("fmDropButtonStyleArrow", 1),
        ("fmDropButtonStyleEllipsis", 2), ("fmDropButtonStyleReduce", 3),
    ]),
    ("fmDragBehavior", &[("fmDragBehaviorDisabled", 0), ("fmDragBehaviorEnabled", 1)]),
    ("fmDragState", &[("fmDragStateEnter", 0), ("fmDragStateLeave", 1), ("fmDragStateOver", 2)]),
    ("fmDropEffect", &[
        ("fmDropEffectNone", 0), ("fmDropEffectCopy", 1), ("fmDropEffectMove", 2),
        ("fmDropEffectCopyOrMove", 3),
    ]),
    ("fmButton", &[("fmButtonLeft", 1), ("fmButtonRight", 2), ("fmButtonMiddle", 4)]),
    ("fmShiftState", &[("fmShiftMask", 1), ("fmCtrlMask", 2), ("fmAltMask", 4)]),
    ("fmMousePointer", &[
        ("fmMousePointerDefault", 0), ("fmMousePointerArrow", 1),
        ("fmMousePointerCross", 2), ("fmMousePointerIBeam", 3),
        ("fmMousePointerSizeNESW", 6), ("fmMousePointerSizeNS", 7),
        ("fmMousePointerSizeNWSE", 8), ("fmMousePointerSizeWE", 9),
        ("fmMousePointerUpArrow", 10), ("fmMousePointerHourglass", 11),
        ("fmMousePointerNoDrop", 12), ("fmMousePointerAppStarting", 13),
        ("fmMousePointerHelp", 14), ("fmMousePointerSizeAll", 15),
        ("fmMousePointerCustom", 99),
    ]),
    ("fmIMEMode", &[
        ("fmIMEModeNoControl", 0), ("fmIMEModeOn", 1), ("fmIMEModeOff", 2),
        ("fmIMEModeDisable", 3), ("fmIMEModeHiragana", 4), ("fmIMEModeKatakana", 5),
        ("fmIMEModeKatakanaHalf", 6), ("fmIMEModeAlphaFull", 7), ("fmIMEModeAlpha", 8),
        ("fmIMEModeHangulFull", 9), ("fmIMEModeHangul", 10),
    ]),
    ("fmPicturePosition", PICTURE_POSITIONS),
    ("fmTransitionEffect", &[
        ("fmTransitionEffectNone", 0), ("fmTransitionEffectCoverUp", 1),
        ("fmTransitionEffectCoverRightUp", 2), ("fmTransitionEffectCoverRight", 3),
        ("fmTransitionEffectCoverRightDown", 4), ("fmTransitionEffectCoverDown", 5),
        ("fmTransitionEffectCoverLeftDown", 6), ("fmTransitionEffectCoverLeft", 7),
        ("fmTransitionEffectCoverLeftUp", 8), ("fmTransitionEffectPushUp", 9),
        ("fmTransitionEffectPushRight", 10), ("fmTransitionEffectPushDown", 11),
        ("fmTransitionEffectPushLeft", 12),
    ]),
    ("fmScrollAction", &[
        ("fmScrollActionNoChange", 0), ("fmScrollActionLineUp", 1),
        ("fmScrollActionLineDown", 2), ("fmScrollActionPageUp", 3),
        ("fmScrollActionPageDown", 4), ("fmScrollActionBegin", 5), ("fmScrollActionEnd", 6),
        ("fmScrollActionPropertyChange", 8), ("fmScrollActionControlRequest", 9),
        ("fmScrollActionFocusRequest", 10),
    ]),
    ("fmScrollBars", &[
        ("fmScrollBarsNone", 0), ("fmScrollBarsHorizontal", 1),
        ("fmScrollBarsVertical", 2), ("fmScrollBarsBoth", 3),
    ]),
    ("fmCycle", &[("fmCycleAllForms", 0), ("fmCycleCurrentForm", 2)]),
    ("fmEnterFieldBehavior", &[("fmEnterFieldBehaviorSelectAll", 0), ("fmEnterFieldBehaviorRecallSelection", 1)]),
    ("fmTextAlign", &[("fmTextAlignLeft", 1), ("fmTextAlignCenter", 2), ("fmTextAlignRight", 3)]),
    ("fmTabOrientation", &[
        ("fmTabOrientationTop", 0), ("fmTabOrientationBottom", 1),
        ("fmTabOrientationLeft", 2), ("fmTabOrientationRight", 3),
    ]),
    ("fmTabStyle", &[("fmTabStyleTabs", 0), ("fmTabStyleButtons", 1), ("fmTabStyleNone", 2)]),
    ("fmPictureAlignment", &[
        ("fmPictureAlignmentTopLeft", 0), ("fmPictureAlignmentTopRight", 1),
        ("fmPictureAlignmentCenter", 2), ("fmPictureAlignmentBottomLeft", 3),
        ("fmPictureAlignmentBottomRight", 4),
    ]),
    ("fmPictureSizeMode", &[
        ("fmPictureSizeModeClip", 0), ("fmPictureSizeModeStretch", 1), ("fmPictureSizeModeZoom", 3),
    ]),
    ("fmMatchEntry", &[("fmMatchEntryFirstLetter", 0), ("fmMatchEntryComplete", 1), ("fmMatchEntryNone", 2)]),
    ("fmListStyle", &[("fmListStylePlain", 0), ("fmListStyleOption", 1)]),
    ("fmMultiSelect", &[
        ("fmMultiSelectSingle", 0), ("fmMultiSelectMulti", 1), ("fmMultiSelectExtended", 2),
    ]),
];

const OFFICE_ENUMS: Enumerations = &[
    ("MsoShapeType", &[
        ("msoShapeTypeMixed", -2), ("msoAutoShape", 1), ("msoCallout", 2),
        ("msoChart", 3), ("msoComment", 4), ("msoFreeform", 5), ("msoGroup", 6),
        ("msoEmbeddedOLEObject", 7), ("msoFormControl", 8), ("msoLine", 9),
        ("msoLinkedOLEObject", 10), ("msoLinkedPicture", 11),
        ("msoOLEControlObject", 12), ("msoPicture", 13), ("msoPlaceholder", 14),
        ("msoTextEffect", 15), ("msoMedia", 16), ("msoTextBox", 17),
        ("msoScriptAnchor", 18), ("msoTable", 19), ("msoCanvas", 20),
        ("msoDiagram", 21), ("msoInk", 22), ("msoInkComment", 23),
        ("msoIgxGraphic", 24), ("msoSlicer", 25), ("msoWebVideo", 26),
        ("msoContentApp", 27), ("msoGraphic", 28), ("msoLinkedGraphic", 29),
        ("mso3DModel", 30), ("msoLinked3DModel", 31),
    ]),
    ("MsoFillType", &[
        ("msoFillMixed", -2), ("msoFillSolid", 1), ("msoFillPatterned", 2),
        ("msoFillGradient", 3), ("msoFillTextured", 4), ("msoFillBackground", 5),
        ("msoFillPicture", 6),
    ]),
    ("MsoColorType", &[
        ("msoColorTypeMixed", -2), ("msoColorTypeRGB", 1), ("msoColorTypeScheme", 2),
        ("msoColorTypeCMYK", 3), ("msoColorTypeCMS", 4), ("msoColorTypeInk", 5),
    ]),
    ("MsoThemeColorIndex", &[
        ("msoThemeColorMixed", -2), ("msoNotThemeColor", 0),
        ("msoThemeColorDark1", 1), ("msoThemeColorLight1", 2),
        ("msoThemeColorDark2", 3), ("msoThemeColorLight2", 4),
        ("msoThemeColorAccent1", 5), ("msoThemeColorAccent2", 6),
        ("msoThemeColorAccent3", 7), ("msoThemeColorAccent4", 8),
        ("msoThemeColorAccent5", 9), ("msoThemeColorAccent6", 10),
        ("msoThemeColorHyperlink", 11), ("msoThemeColorFollowedHyperlink", 12),
        ("msoThemeColorText1", 13), ("msoThemeColorBackground1", 14),
        ("msoThemeColorText2", 15), ("msoThemeColorBackground2", 16),
    ]),
    ("MsoLineDashStyle", &[
        ("msoLineDashStyleMixed", -2), ("msoLineSolid", 1), ("msoLineSquareDot", 2),
        ("msoLineRoundDot", 3), ("msoLineDash", 4), ("msoLineDashDot", 5),
        ("msoLineDashDotDot", 6), ("msoLineLongDash", 7), ("msoLineLongDashDot", 8),
    ]),
    (
        "MsoTriState",
        &[
            ("msoTrue", -1),
            ("msoFalse", 0),
            ("msoCTrue", 1),
            ("msoTriStateMixed", -2),
            ("msoTriStateToggle", -3),
        ],
    ),
    (
        "MsoPictureColorType",
        &[
            ("msoPictureAutomatic", 1),
            ("msoPictureGrayscale", 2),
            ("msoPictureBlackAndWhite", 3),
            ("msoPictureWatermark", 4),
            ("msoPictureMixed", -2),
        ],
    ),
    (
        "MsoAutomationSecurity",
        &[
            ("msoAutomationSecurityLow", 1),
            ("msoAutomationSecurityByUI", 2),
            ("msoAutomationSecurityForceDisable", 3),
        ],
    ),
];

pub(super) fn automation_classes(bytes: &[u8]) -> Vec<ibis_vba::AutomationClass> {
    let Some(directory) = read_directory(bytes).ok() else {
        return Vec::new();
    };
    let Some(parsed) = ReferenceDirectory::read(&directory) else {
        return Vec::new();
    };
    let mut classes = Vec::new();
    for reference in &parsed.entries {
        let Some(id) = reference.catalog_identity() else {
            continue;
        };
        // Keep reference order for unqualified bindings. A missing
        // registration leaves portable declarations available below.
        #[cfg(windows)]
        if let Ok(registered) = registered_windows::approved_classes(id, reference.name.as_deref()) {
            classes.extend(registered);
        }
        if id.major == 1 && id.minor == 2 && id.guid.eq_ignore_ascii_case(REFEDIT_LIBRARY_GUID) {
            let alias = reference.name.as_deref().filter(|name| !name.is_empty()).unwrap_or("RefEdit");
            for name in [format!("{alias}.RefEdit"), "RefEdit".into()] {
                classes.push(ibis_vba::AutomationClass {
                    name,
                    program_id: String::new(),
                    object_type: "RefEdit".into(),
                });
            }
            continue;
        }
        if id.major == 2 && id.guid.eq_ignore_ascii_case(FORMS_LIBRARY_GUID) {
            if let Some(alias) = reference.name.as_deref().filter(|name| {
                !name.is_empty() && !name.eq_ignore_ascii_case("MSForms")
            }) {
                for class in [
                    "Control", "Controls", "Frame", "Label", "Image", "CommandButton",
                    "TextBox", "CheckBox", "OptionButton", "ToggleButton", "ListBox",
                    "ComboBox", "SpinButton", "ScrollBar", "TabStrip", "Tabs", "Tab",
                    "MultiPage", "Pages", "Page", "ReturnBoolean", "ReturnInteger",
                    "ReturnSingle",
                ] {
                    let object_type = match class {
                        "Page" | "Tab" => format!("MSForms.{class}"),
                        _ => class.into(),
                    };
                    classes.push(ibis_vba::AutomationClass {
                        name: format!("{alias}.{class}"),
                        program_id: String::new(),
                        object_type,
                    });
                }
            }
            continue;
        }
        if reference.kind != 0x0d {
            continue;
        }
        if ado::library_guid(&id).is_some() {
            let library = reference.name.as_deref().filter(|name| !name.is_empty()).unwrap_or("ADODB");
            for class in ["Stream", "Connection", "Command", "Recordset", "Parameter", "Parameters", "Field", "Fields", "Error", "Errors", "Property", "Properties"] {
                let program_id = if matches!(class, "Stream" | "Connection" | "Command" | "Recordset" | "Parameter") {
                    format!("ADODB.{class}")
                } else {
                    String::new()
                };
                for name in [format!("{library}.{class}"), class.to_owned()] {
                    classes.push(ibis_vba::AutomationClass { name, program_id: program_id.clone(), object_type: class.to_owned() });
                }
            }
            continue;
        }
        if id.major == 6 && id.minor == 0
            && id.guid.eq_ignore_ascii_case(MSXML6_GUID)
        {
            let library = reference.name.as_deref().filter(|name| !name.is_empty()).unwrap_or("MSXML2");
            for (class, object_type, program_id) in [
                ("DOMDocument60", "DOMDocument60", "MSXML2.DOMDocument.6.0"),
                ("IXMLDOMDocument", "DOMDocument60", ""),
                ("IXMLDOMDocument2", "DOMDocument60", ""),
                ("IXMLDOMDocument3", "DOMDocument60", ""),
                ("IXMLDOMNode", "IXMLDOMNode", ""),
                ("IXMLDOMElement", "IXMLDOMElement", ""),
                ("IXMLDOMAttribute", "IXMLDOMAttribute", ""),
                ("IXMLDOMCharacterData", "IXMLDOMCharacterData", ""),
                ("IXMLDOMText", "IXMLDOMText", ""),
                ("IXMLDOMCDATASection", "IXMLDOMCDATASection", ""),
                ("IXMLDOMComment", "IXMLDOMComment", ""),
                ("IXMLDOMDocumentFragment", "IXMLDOMDocumentFragment", ""),
                ("IXMLDOMProcessingInstruction", "IXMLDOMProcessingInstruction", ""),
                ("IXMLDOMDocumentType", "IXMLDOMDocumentType", ""),
                ("IXMLDOMEntity", "IXMLDOMEntity", ""),
                ("IXMLDOMEntityReference", "IXMLDOMEntityReference", ""),
                ("IXMLDOMNotation", "IXMLDOMNotation", ""),
                ("IXMLDOMNodeList", "IXMLDOMNodeList", ""),
                ("IXMLDOMNamedNodeMap", "IXMLDOMNamedNodeMap", ""),
                ("IXMLDOMParseError", "IXMLDOMParseError", ""),
            ] {
                for name in [format!("{library}.{class}"), class.to_owned()] {
                    classes.push(ibis_vba::AutomationClass {
                        name,
                        program_id: program_id.into(),
                        object_type: object_type.into(),
                    });
                }
            }
            continue;
        }
        let (library, class, program_id) = if id.major == 1
            && id
                .guid
                .eq_ignore_ascii_case("{420B2830-E718-11CF-893D-00A0C9054228}")
        {
            ("Scripting", "Dictionary", "Scripting.Dictionary")
        } else if id.major == 5
            && id.minor == 5
            && id
                .guid
                .eq_ignore_ascii_case("{3F4DACA7-160D-11D2-A8E9-00104B365C9F}")
        {
            ("VBScript_RegExp_55", "RegExp", "VBScript.RegExp")
        } else {
            continue;
        };
        let library = reference.name.as_deref().unwrap_or(library);
        if program_id == "Scripting.Dictionary" {
            for (class, program_id) in [("FileSystemObject", "Scripting.FileSystemObject"), ("TextStream", ""), ("File", ""), ("Folder", ""), ("Files", ""), ("Folders", "")] {
                for name in [format!("{library}.{class}"), class.to_owned()] {
                    classes.push(ibis_vba::AutomationClass {
                        name,
                        program_id: program_id.into(),
                        object_type: class.into(),
                    });
                }
            }
        }
        for name in [format!("{library}.{class}"), class.to_owned()] {
            classes.push(ibis_vba::AutomationClass {
                name,
                program_id: program_id.into(),
                object_type: class.into(),
            });
        }
        if program_id == "VBScript.RegExp" {
            for result in ["MatchCollection", "Match", "SubMatches"] {
                for name in [format!("{library}.{result}"), result.to_owned()] {
                    classes.push(ibis_vba::AutomationClass {
                        name,
                        program_id: String::new(),
                        object_type: result.to_owned(),
                    });
                }
            }
        }
    }
    classes
}

fn read_directory(bytes: &[u8]) -> Result<Vec<u8>, String> {
    let mut file =
        cfb::CompoundFile::open(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    let compressed = read_stream(&mut file, "/VBA/dir", MAX_DIRECTORY_BYTES)?;
    decompress(&compressed, MAX_DIRECTORY_BYTES)
}

pub(super) fn has_stdole(bytes: &[u8]) -> Result<bool, String> {
    Ok(reference_directory(bytes)?.entries.iter().any(|entry| {
        library_id(&entry.identifier).is_some_and(|id| {
            id.guid
                .eq_ignore_ascii_case(STDOLE_GUID)
                && id.major == 2
        })
    }))
}

pub(super) fn inspect(bytes: &[u8]) -> Result<Vec<String>, String> {
    Ok(reference_directory(bytes)?
        .entries
        .into_iter()
        .map(|entry| entry.label())
        .collect())
}

pub(super) struct ReferenceChoice {
    pub name: String,
    pub detail: String,
    pub move_up: bool,
    pub move_down: bool,
    pub remove: bool,
    pub browse: bool,
}

pub(super) fn has_library_name(bytes: &[u8], name: &str) -> Result<bool, String> {
    Ok(["Excel", "VBA"]
        .iter()
        .any(|lib| name.eq_ignore_ascii_case(lib))
        || reference_directory(bytes)?.entries.iter().any(|entry| {
            entry
                .name
                .as_deref()
                .is_some_and(|lib| reference_names_match(name, lib))
        }))
}

pub(super) fn choices(bytes: &[u8]) -> Result<Vec<ReferenceChoice>, String> {
    Ok(reference_directory(bytes)?.choices())
}

pub(super) fn resolution_report(bytes: &[u8]) -> Result<Vec<(String, &'static str)>, String> {
    let directory = reference_directory(bytes)?;
    let choices = directory.choices();
    Ok(directory.entries.iter().zip(choices).map(|(reference, choice)| {
        (choice.name, reference.resolution())
    }).collect())
}

fn reference_directory(bytes: &[u8]) -> Result<ReferenceDirectory, String> {
    ReferenceDirectory::read(&read_directory(bytes)?)
        .ok_or_else(|| "Invalid or unsupported VBA reference records".into())
}

pub(super) enum Edit {
    AddRegistered { name: String, libid: String },
    Remove(usize),
    MoveUp(usize),
    MoveDown(usize),
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
struct LibraryId<'a> {
    guid: &'a str,
    major: u16,
    minor: u16,
    lcid: u32,
}

fn library_id(libid: &str) -> Option<LibraryId<'_>> {
    let mut fields = libid.splitn(5, '#');
    let kind_and_guid = fields.next()?;
    let guid = kind_and_guid
        .strip_prefix("*\\G")
        .or_else(|| kind_and_guid.strip_prefix("*\\H"))?;
    let core = guid.strip_prefix('{')?.strip_suffix('}')?;
    let lengths = [8, 4, 4, 4, 12];
    let mut groups = core.split('-');
    for length in lengths {
        let group = groups.next()?;
        if group.len() != length || !group.bytes().all(|byte| byte.is_ascii_hexdigit()) {
            return None;
        }
    }
    if groups.next().is_some() {
        return None;
    }
    let (major, minor) = fields.next()?.split_once('.')?;
    let lcid = fields.next()?;
    let valid_hex = |value: &str, limit| {
        !value.is_empty()
            && value.len() <= limit
            && value.bytes().all(|byte| byte.is_ascii_hexdigit())
    };
    if !valid_hex(major, 4) || !valid_hex(minor, 4) || !valid_hex(lcid, 8) {
        return None;
    }
    fields.next()?; // Path.
    let description = fields.next()?;
    if description.chars().count() > 255 || libid.chars().any(char::is_control) {
        return None;
    }
    Some(LibraryId {
        guid,
        major: u16::from_str_radix(major, 16).ok()?,
        minor: u16::from_str_radix(minor, 16).ok()?,
        lcid: u32::from_str_radix(lcid, 16).ok()?,
    })
}

fn compound_guid(guid: &str) -> Option<[u8; 16]> {
    let digits = guid.strip_prefix('{')?.strip_suffix('}')?.replace('-', "");
    let mut bytes = u128::from_str_radix(&digits, 16).ok()?.to_be_bytes();
    bytes[..4].reverse();
    bytes[4..6].reverse();
    bytes[6..8].reverse();
    Some(bytes)
}

#[cfg(any(windows, test))]
fn registered_type_library_file_exists(path: &std::path::Path) -> bool {
    path.is_file()
        || path
            .file_name()
            .and_then(std::ffi::OsStr::to_str)
            .is_some_and(|resource| {
                resource.bytes().all(|byte| byte.is_ascii_digit())
                    && resource.parse::<u16>().is_ok()
            })
            && path.parent().is_some_and(std::path::Path::is_file)
}

struct Reference {
    name: Option<String>,
    identifier: String,
    record: Range<usize>,
    kind: u16,
    control_library: Option<[u8; 16]>,
}

impl Reference {
    // The design-time extended library may reside in a workbook or EXD file.
    // Only the original control library identity can be resolved via OLE.
    fn catalog_identity(&self) -> Option<LibraryId<'_>> {
        let library = library_id(&self.identifier)?;
        match self.kind {
            0x0d => Some(library),
            0x2f if self
                .control_library
                .is_some_and(|guid| compound_guid(library.guid) == Some(guid)) =>
            {
                Some(library)
            }
            _ => None,
        }
    }

    fn resolution(&self) -> &'static str {
        if self.is_external_project() {
            return "xlsx.vba-reference-status-external";
        }
        if self.control_library == compound_guid("{0D452EE1-E08F-101A-852E-02608C4D0BB4}") {
            return "xlsx.vba-reference-status-builtin";
        }
        let Some(identity) = library_id(&self.identifier) else {
            return "xlsx.vba-reference-status-invalid";
        };
        if self.catalog_identity().is_some_and(|id| {
            id.major == 1 && id.minor == 2 && id.guid.eq_ignore_ascii_case(REFEDIT_LIBRARY_GUID)
        }) {
            return "xlsx.vba-reference-status-builtin";
        }
        if matches!(
            (identity.guid.to_ascii_lowercase().as_str(), identity.major),
            ("{000204ef-0000-0000-c000-000000000046}", 4)
                | ("{00020813-0000-0000-c000-000000000046}", 1)
                | ("{0d452ee1-e08f-101a-852e-02608c4d0bb4}", 2)
                | ("{00020430-0000-0000-c000-000000000046}", 2)
        ) {
            return "xlsx.vba-reference-status-builtin";
        }
        #[cfg(windows)]
        {
            return if self.catalog_identity().as_ref().is_some_and(|identity| {
                registered_windows::registered_path(identity)
                    .is_ok_and(|(_, path)| registered_type_library_file_exists(std::path::Path::new(&path)))
            }) {
                "xlsx.vba-reference-status-registered"
            } else {
                "xlsx.vba-reference-status-unavailable"
            };
        }
        #[cfg(not(windows))]
        if matches!(
            (identity.guid.to_ascii_lowercase().as_str(), identity.major, identity.minor),
            ("{420b2830-e718-11cf-893d-00a0c9054228}", 1, 0)
                | ("{3f4daca7-160d-11d2-a8e9-00104b365c9f}", 5, 5)
        ) {
            "xlsx.vba-reference-status-builtin"
        } else {
            "xlsx.vba-reference-status-platform"
        }
    }

    fn label(&self) -> String {
        match &self.name {
            Some(name) => format!("{name}: {}", self.identifier),
            None => self.identifier.clone(),
        }
    }

    fn optional_registered(&self) -> bool {
        self.kind == 0x0d
            && library_id(&self.identifier).is_some_and(|library| {
                ![
                    "{000204EF-0000-0000-C000-000000000046}", // VBA.
                    "{00020813-0000-0000-C000-000000000046}", // Excel.
                    "{0D452EE1-E08F-101A-852E-02608C4D0BB4}", // MSForms.
                ]
                .iter()
                .any(|guid| guid.eq_ignore_ascii_case(library.guid))
            })
    }

    fn is_external_project(&self) -> bool {
        self.kind == 0x0e
    }

    fn can_move(&self) -> bool {
        self.is_external_project() || self.optional_registered()
    }
}

struct ReferenceDirectory {
    entries: Vec<Reference>,
    end: usize,
    code_page: u16,
}

struct Records<'a>(&'a [u8]);

impl<'a> Records<'a> {
    fn take(&mut self, count: usize) -> Option<&'a [u8]> {
        let (bytes, rest) = self.0.split_at_checked(count)?;
        self.0 = rest;
        Some(bytes)
    }

    fn id(&self) -> Option<u16> {
        Some(u16::from_le_bytes(*self.0.first_chunk()?))
    }

    fn length_prefixed(&mut self) -> Option<&'a [u8]> {
        let count = u32::from_le_bytes(self.take(4)?.try_into().ok()?);
        self.take(count as usize)
    }

    fn record(&mut self, id: u16) -> Option<&'a [u8]> {
        if self.id()? != id {
            return None;
        }
        self.take(2)?;
        self.length_prefixed()
    }

    fn name(&mut self) -> Option<Option<String>> {
        if self.id()? != 0x16 {
            return Some(None);
        }
        self.record(0x16)?;
        let (units, remainder) = self.record(0x3e)?.as_chunks::<2>();
        if !remainder.is_empty() {
            return None;
        }
        let name = String::from_utf16(
            &units
                .iter()
                .copied()
                .map(u16::from_le_bytes)
                .collect::<Vec<_>>(),
        )
        .ok()?;
        Some(Some(name))
    }
}

impl ReferenceDirectory {
    fn choices(&self) -> Vec<ReferenceChoice> {
        self.entries
            .iter()
            .enumerate()
            .map(|(index, reference)| {
                let name = reference.name.as_deref().filter(|name| !name.is_empty());
                let name = name.unwrap_or_else(|| {
                    reference
                        .identifier
                        .rsplit_once('#')
                        .filter(|_| library_id(&reference.identifier).is_some())
                        .map_or(reference.identifier.as_str(), |(_, title)| title)
                });
                ReferenceChoice {
                    name: format!("{}. {name}", index + 1),
                    detail: reference.label(),
                    move_up: self
                        .moving_entries(index.checked_sub(1), Some(index))
                        .is_ok(),
                    move_down: self
                        .moving_entries(Some(index), index.checked_add(1))
                        .is_ok(),
                    remove: self.removable_entry(index).is_ok(),
                    browse: reference.catalog_identity().is_some(),
                }
            })
            .collect()
    }

    fn moving_entries(
        &self,
        first: Option<usize>,
        second: Option<usize>,
    ) -> Result<(&Reference, &Reference), String> {
        let entry = |index: Option<usize>| index.and_then(|index| self.entries.get(index));
        let (Some(first), Some(second)) = (entry(first), entry(second)) else {
            return Err("The reference cannot move beyond the end of the list".into());
        };
        if !first.can_move() || !second.can_move() {
            return Err("Only adjacent optional references can change priority".into());
        }
        Ok((first, second))
    }

    fn removable_entry(&self, index: usize) -> Result<&Reference, String> {
        let entry = self
            .entries
            .get(index)
            .ok_or("Reference number is out of range")?;
        if entry.is_external_project() {
            return Ok(entry);
        }
        if !entry.optional_registered() {
            return Err(
                "Only optional type libraries and external VBA projects can be removed".into(),
            );
        }
        let selected = library_id(&entry.identifier).ok_or("Invalid type library identifier")?;
        let selected_guid = compound_guid(selected.guid).ok_or("Invalid type library GUID")?;
        if self.entries.iter().any(|other| {
            other.kind == 0x2f
                && (other.control_library == Some(selected_guid)
                    || library_id(&other.identifier)
                        .is_some_and(|control| control.guid.eq_ignore_ascii_case(selected.guid)))
        }) {
            return Err("This reference is used by an embedded control".into());
        }
        Ok(entry)
    }

    fn read(directory: &[u8]) -> Option<Self> {
        let mut parsed = Self::read_records(directory)?;
        // Excel exposes these host libraries first in VBProject.References even
        // when neither library has an MS-OVBA reference record.
        for (index, (name, identifier)) in [
            (
                "VBA",
                r"*\G{000204EF-0000-0000-C000-000000000046}#4.2#0##Visual Basic For Applications",
            ),
            (
                "Excel",
                r"*\G{00020813-0000-0000-C000-000000000046}#1.9#0##Microsoft Excel Object Library",
            ),
        ]
        .into_iter()
        .enumerate()
        {
            let builtin = library_id(identifier)?;
            if !parsed.entries.iter().any(|entry| {
                library_id(&entry.identifier)
                    .is_some_and(|existing| existing.guid.eq_ignore_ascii_case(builtin.guid))
            }) {
                parsed.entries.insert(
                    index.min(parsed.entries.len()),
                    Reference {
                        name: Some(name.into()),
                        identifier: identifier.into(),
                        record: 0..0,
                        kind: 0x0d,
                        control_library: None,
                    },
                );
            }
        }
        Some(parsed)
    }

    fn read_records(directory: &[u8]) -> Option<Self> {
        let mut records = Records(directory);
        records.record(0x01)?; // PROJECTSYSKIND
        if records.id()? == 0x4a {
            records.record(0x4a)?; // PROJECTCOMPATVERSION
        }
        records.record(0x02)?;
        records.record(0x14)?;
        let code_page = u16::from_le_bytes(records.record(0x03)?.try_into().ok()?);
        let encoding = codepage::to_encoding(code_page)?;
        for id in [0x04, 0x05, 0x40, 0x06, 0x3d, 0x07, 0x08] {
            records.record(id)?;
        }
        // PROJECTVERSION has a four-byte reserved field, not a payload length.
        if records.id()? != 0x09 {
            return None;
        }
        records.take(12)?;
        if records.id()? == 0x0c {
            records.record(0x0c)?;
            records.record(0x3c)?;
        }

        let decode = |bytes| {
            let (text, invalid) = encoding.decode_without_bom_handling(bytes);
            (!invalid && !text.contains('\0')).then(|| text.into_owned())
        };
        let mut references = Vec::new();
        while records.id()? != 0x0f {
            if references.len() >= 256 {
                return None;
            }
            let start = directory.len() - records.0.len();
            let mut name = records.name()?;
            let kind = records.id()?;
            let original = if kind == 0x33 {
                Some(decode(records.record(0x33)?)?)
            } else {
                None
            };
            let kind = records.id()?;
            records.take(6)?; // Record ID and an advisory total size.
            let mut control_library = None;
            let identifier = match kind {
                0x0d if original.is_none() => {
                    let library = records.length_prefixed()?;
                    records.take(6)?;
                    decode(library)?
                }
                0x0e if original.is_none() => {
                    let absolute = decode(records.length_prefixed()?)?;
                    let relative = decode(records.length_prefixed()?)?;
                    let major = u32::from_le_bytes(records.take(4)?.try_into().ok()?);
                    let minor = u16::from_le_bytes(records.take(2)?.try_into().ok()?);
                    format!("{absolute}  ({relative}, {major}.{minor})")
                }
                0x2f => {
                    records.length_prefixed()?;
                    records.take(6)?;
                    let extended_name = records.name()?;
                    if records.id()? != 0x30 {
                        return None;
                    }
                    records.take(6)?;
                    let extended = decode(records.length_prefixed()?)?;
                    records.take(6)?; // Reserved fields.
                    control_library = Some(records.take(16)?.try_into().ok()?);
                    records.take(4)?; // Cookie.
                    name = name.or(extended_name);
                    original.unwrap_or(extended)
                }
                _ => return None,
            };
            references.push(Reference {
                name,
                identifier,
                record: start..directory.len() - records.0.len(),
                kind,
                control_library,
            });
        }
        Some(Self {
            entries: references,
            end: directory.len() - records.0.len(),
            code_page,
        })
    }
}

pub(super) fn apply(directory: &mut Vec<u8>, edit: &Edit) -> Result<(), String> {
    let parsed = ReferenceDirectory::read(directory)
        .ok_or("Invalid or unsupported VBA reference records")?;
    match edit {
        Edit::MoveUp(index) | Edit::MoveDown(index) => {
            let (first, second) = if matches!(edit, Edit::MoveUp(_)) {
                (index.checked_sub(1), Some(*index))
            } else {
                (Some(*index), index.checked_add(1))
            };
            let (first, second) = parsed.moving_entries(first, second)?;
            directory[first.record.start..second.record.end].rotate_left(first.record.len());
        }
        Edit::Remove(index) => {
            let entry = parsed.removable_entry(*index)?;
            directory.drain(entry.record.clone());
        }
        Edit::AddRegistered { name, libid } => {
            let identity = library_id(libid).ok_or("Invalid MS-OVBA type library identifier")?;
            let mut chars = name.chars();
            if !chars.next().is_some_and(char::is_alphabetic)
                || !chars.all(|ch| ch.is_alphanumeric() || ch == '_')
                || name.chars().count() > 255
            {
                return Err("Invalid VBA reference name".into());
            }
            if parsed.entries.len() >= 256
                || parsed.entries.iter().any(|entry| {
                    entry
                        .name
                        .as_ref()
                        .is_some_and(|existing| reference_names_match(existing, name))
                        || library_id(&entry.identifier).is_some_and(|existing| {
                            existing.guid.eq_ignore_ascii_case(identity.guid)
                        })
                })
            {
                return Err("Duplicate VBA reference or reference count limit reached".into());
            }
            let encoding =
                codepage::to_encoding(parsed.code_page).ok_or("Unsupported project code page")?;
            let (name_bytes, _, name_loss) = encoding.encode(name);
            let (libid_bytes, _, libid_loss) = encoding.encode(libid);
            if name_loss || libid_loss {
                return Err("The reference cannot be encoded in the project code page".into());
            }
            let unicode: Vec<u8> = name.encode_utf16().flat_map(u16::to_le_bytes).collect();
            let mut record = Vec::new();
            push_record(&mut record, 0x16, &name_bytes);
            push_record(&mut record, 0x3e, &unicode);
            let mut payload = Vec::new();
            payload.extend_from_slice(&(libid_bytes.len() as u32).to_le_bytes());
            payload.extend_from_slice(&libid_bytes);
            payload.extend_from_slice(&[0; 6]);
            push_record(&mut record, 0x0d, &payload);
            directory.splice(parsed.end..parsed.end, record);
        }
    }
    Ok(())
}

/// A designer's VBFrame requires an MS-OVBA REFERENCECONTROL for its type library.
pub(super) fn ensure_forms_reference(directory: &mut Vec<u8>) -> Result<(), String> {
    const NAME: &str = "MSForms";
    const FORMS_GUID: &str = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}";
    const TITLE: &str = "Microsoft Forms 2.0 Object Library";

    let parsed = ReferenceDirectory::read(directory)
        .ok_or("Invalid or unsupported VBA reference records")?;
    let guid = compound_guid(FORMS_GUID).expect("fixed Forms GUID");
    if parsed
        .entries
        .iter()
        .any(|reference| reference.control_library == Some(guid))
    {
        return Ok(());
    }
    let registered = parsed.entries.iter().find(|reference| {
        reference.kind == 0x0d
            && library_id(&reference.identifier)
                .is_some_and(|identity| identity.guid.eq_ignore_ascii_case(FORMS_GUID))
    });
    if registered.is_none() && parsed.entries.len() >= 256 {
        return Err("VBA reference count limit reached".into());
    }

    let alias = registered
        .and_then(|reference| reference.name.as_deref())
        .unwrap_or(NAME);
    if parsed.entries.iter().any(|reference| {
        registered.is_none_or(|registered| registered.record != reference.record)
            && reference
                .name
                .as_deref()
                .is_some_and(|name| name.eq_ignore_ascii_case(alias))
    }) {
        return Err("The Forms designer reference conflicts with another reference name".into());
    }
    let encoding =
        codepage::to_encoding(parsed.code_page).ok_or("Unsupported project code page")?;
    let (name_bytes, _, name_loss) = encoding.encode(alias);
    let original = registered.map_or_else(
        || format!(r"*\G{FORMS_GUID}#2.0#0#FM20.DLL#{TITLE}"),
        |reference| reference.identifier.clone(),
    );
    let (original, _, original_loss) = encoding.encode(&original);
    if name_loss || original_loss {
        return Err("The Forms reference cannot be encoded in the project code page".into());
    }
    let mut name = Vec::new();
    let unicode: Vec<u8> = alias.encode_utf16().flat_map(u16::to_le_bytes).collect();
    push_record(&mut name, 0x16, &name_bytes);
    push_record(&mut name, 0x3e, &unicode);

    let mut control = name.clone();
    push_record(&mut control, 0x33, &original);

    let twiddled = br"*\G{00000000-0000-0000-0000-000000000000}#0.0#0##";
    let mut payload = Vec::new();
    payload.extend_from_slice(&(twiddled.len() as u32).to_le_bytes());
    payload.extend_from_slice(twiddled);
    payload.extend_from_slice(&[0; 6]);
    push_record(&mut control, 0x2f, &payload);
    control.extend_from_slice(&name);

    let extended_guid = uuid::Uuid::new_v4()
        .hyphenated()
        .to_string()
        .to_ascii_uppercase();
    let extended = format!(r"*\G{{{extended_guid}}}#2.0#0#MSForms.exd#{TITLE}");
    payload.clear();
    payload.extend_from_slice(&(extended.len() as u32).to_le_bytes());
    payload.extend_from_slice(extended.as_bytes());
    payload.extend_from_slice(&[0; 6]);
    payload.extend_from_slice(&guid);
    payload.extend_from_slice(&1u32.to_le_bytes());
    push_record(&mut control, 0x30, &payload);

    let range = registered.map_or(parsed.end..parsed.end, |reference| reference.record.clone());
    directory.splice(range, control);
    Ok(())
}

fn push_record(bytes: &mut Vec<u8>, kind: u16, payload: &[u8]) {
    bytes.extend_from_slice(&kind.to_le_bytes());
    bytes.extend_from_slice(&(payload.len() as u32).to_le_bytes());
    bytes.extend_from_slice(payload);
}

#[cfg(test)]
mod tests {
    use super::ReferenceDirectory;

    #[test]
    fn vba_reference_return_graph_honors_identity_priority_and_cycles() {
        use super::{CatalogLibraryId, CatalogMember, CatalogReturn, CatalogType, related_types};
        let id = CatalogLibraryId { guid: 7, major: 2, minor: 1, lcid: 0 };
        let edge = |name: &str, library_id| CatalogMember {
            name: name.to_owned(), detail: String::new(), kind: lsp_types::CompletionItemKind::METHOD,
            result: Some(CatalogReturn { name: name.into(), library_id }), enum_value: None,
        };
        let root = CatalogType {
            library: "Alias".into(), library_id: id, name: "Entry".into(), priority: 3,
            enumeration: false, object_type: true,
            members: vec![edge("List", id), edge("LIST", id), edge("Foreign", CatalogLibraryId { minor: 2, ..id })],
        };
        let result = related_types(&root, |name| Ok(Some(match name {
            "List" => vec![edge("Item", id)],
            "Item" => vec![edge("entry", id)],
            other => panic!("unexpected lookup {other}"),
        }))).unwrap();
        assert_eq!(result.iter().map(|item| item.name.as_str()).collect::<Vec<_>>(), ["List", "Item"]);
        assert!(result.iter().all(|item| item.priority == 3 && item.library == "Alias" && item.library_id == id));
        assert!(related_types(&root, |_| Err("invalid descriptor".into())).is_err());
    }

    #[test]
    fn vba_browser_follows_cross_library_returns_only_with_matching_project_identity() {
        use super::{BrowserResult, CatalogLibraryId, CatalogMember, CatalogReturn, CatalogType, Reference};
        let a = CatalogLibraryId { guid: 1, major: 2, minor: 1, lcid: 0 };
        let b = CatalogLibraryId { guid: 2, ..a };
        let entry = |guid| Reference {
            name: None, identifier: format!(r"*\G{{00000000-0000-0000-0000-{guid:012x}}}#2.1#0##"),
            record: 0..0, kind: 0x0d, control_library: None,
        };
        let member = |id, name: &str| CatalogMember {
            name: name.into(), detail: String::new(), kind: lsp_types::CompletionItemKind::METHOD,
            result: Some(CatalogReturn { library_id: id, name: name.into() }), enum_value: None,
        };
        let browser = |library_id, name: &str, members, priority| BrowserResult {
            message: String::new(), related: Vec::new(),
            catalog_type: Some(CatalogType {
                library: "Alias".into(), library_id, name: name.into(), members, priority,
                enumeration: false, object_type: true,
            }),
        };
        let mut result = browser(a, "Root", vec![
            member(b, "Child"), member(b, "child"),
            member(CatalogLibraryId { minor: 9, ..b }, "WrongVersion"),
            member(CatalogLibraryId { lcid: 1041, ..b }, "WrongLocale"),
            member(CatalogLibraryId { guid: 3, ..a }, "Missing"),
        ], 0);
        let mut calls = 0;
        super::follow_project_returns(&mut result, &[entry(1), entry(2), entry(2)], |index, name| {
            assert_eq!((index, name), (1, "Child"));
            calls += 1;
            Ok(Some(browser(b, name, vec![member(a, "Root")], index)))
        }).unwrap();
        assert_eq!(calls, 1);
        assert_eq!(result.related.len(), 1);
        assert_eq!(result.related[0].library_id, b);

        let mut members = (0..150).map(|i| member(b, if i % 2 == 0 { "Missing" } else { "missing" }))
            .collect::<Vec<_>>();
        members.push(member(b, "Reachable"));
        let mut result = browser(a, "Root", members, 0);
        let mut looked_up = Vec::new();
        super::follow_project_returns(&mut result, &[entry(1), entry(2)], |index, name| {
            looked_up.push(name.to_owned());
            Ok((name == "Reachable").then(|| browser(b, name, vec![], index)))
        }).unwrap();
        assert_eq!(looked_up, ["Missing", "Reachable"]);
        assert_eq!(result.related[0].name, "Reachable");
    }

    #[test]
    fn new_workbook_uses_the_default_excel_reference_order() {
        use super::super::{MAX_PROJECT_BYTES, writer};
        let identities = |project: &[u8]| {
            ReferenceDirectory::read(&super::read_directory(project).unwrap())
                .unwrap()
                .entries
                .iter()
                .map(|entry| {
                    let id = super::library_id(&entry.identifier).unwrap();
                    (id.guid.to_ascii_lowercase(), id.major, id.minor)
                })
                .collect::<Vec<_>>()
        };
        let generated =
            writer::create_workbook_project("Option Explicit", "ThisWorkbook", &["Sheet1".into()])
                .unwrap();
        let ids = identities(&generated);
        assert_eq!(
            ids,
            [
                ("{000204ef-0000-0000-c000-000000000046}".into(), 4, 2),
                ("{00020813-0000-0000-c000-000000000046}".into(), 1, 9),
                ("{00020430-0000-0000-c000-000000000046}".into(), 2, 0),
                ("{2df8d04c-5bfa-101b-bde5-00aa0044de52}".into(), 2, 0),
            ]
        );
        if let Some(path) = std::env::var_os("IBIS_VBA_NATIVE_DEFAULT_PROJECT") {
            let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
            let project = workbook
                .source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap();
            assert_eq!(identities(&project), ids);
        }
    }

    #[test]
    fn vba_portable_browser_respects_selected_reference_alias_and_member_scope() {
        use super::{Edit, choices, browse_portable_enums, startup_reference_enums};
        use crate::vba_inspector::writer::{create_workbook_project, edit_references};

        let project = create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[]).unwrap();
        let index = choices(&project).unwrap().len();
        let bytes = edit_references(project, &Edit::AddRegistered {
            name: "Scripts".into(),
            libid: r"*\G{420B2830-E718-11CF-893D-00A0C9054228}#1.0#0#C:\missing\scrrun.dll#Scripting".into(),
        }).unwrap();
        let catalog = startup_reference_enums(&bytes);
        let browse = |selected, query| browse_portable_enums(&catalog, selected, query);
        assert!(browse(Some(index), "").unwrap().message.contains("Scripts.IOMode"));
        assert!(browse(None, "Scripts.IOMode").unwrap().message.contains("ForReading"));
        let focused = browse(None, "scripts.iomode.forwriting").unwrap();
        assert!(focused.message.contains("Scripts.IOMode.ForWriting"));
        assert!(!focused.message.contains("ForReading"));
        assert_eq!(browse(Some(index), "IOMode.ForWriting").unwrap().message, focused.message);
        assert_eq!(browse(None, "iomode.ForWriting").unwrap().message, focused.message);
        assert!(browse(None, "IOMode.Missing").is_err());
        let mut collision = catalog.clone();
        let mut shadow = catalog.iter().find(|item| item.name == "IOMode").unwrap().clone();
        shadow.library = "IOMode".into();
        shadow.name = "Shadow".into();
        shadow.members.clear();
        collision.push(shadow);
        assert!(browse_portable_enums(&collision, None, "IOMode.ForWriting").is_err());
        for selected in [None, Some(index)] {
            for query in ["ForWriting", "Scripts.forwriting"] {
                let result = browse(selected, query).unwrap();
                assert_eq!(result.message, focused.message);
                assert_eq!(result.catalog_type.unwrap().name, "IOMode");
            }
        }
        assert!(browse(None, "Other.ForWriting").is_err());
        assert!(browse(Some(index), "ForWriting.Missing").is_err());
        let mut priority = catalog.clone();
        for entry in &mut priority {
            entry.priority += 1;
            entry.library = "Later".into();
        }
        priority.extend(catalog.clone());
        let result = browse_portable_enums(&priority, None, "ForWriting").unwrap();
        assert_eq!(result.message, focused.message);
        assert!(browse(Some(index), "Other.IOMode.ForWriting").is_err());
        assert!(browse(None, "Scripts.IOMode.Missing").is_err());
        assert!(browse(Some(usize::MAX), "").is_err());
    }

    #[test]
    fn selected_reference_browser_accepts_qualified_paths_without_changing_library() {
        use super::selected_browser_query;

        let alias = Some("Scripts");
        assert_eq!(selected_browser_query("", alias).unwrap(), (None, "", None));
        assert_eq!(
            selected_browser_query("CompareMethod.TextCompare", alias).unwrap(),
            (None, "CompareMethod", Some("TextCompare"))
        );
        assert_eq!(
            selected_browser_query("sCRIPts.CompareMethod.TextCompare", alias).unwrap(),
            (None, "CompareMethod", Some("TextCompare"))
        );
        assert_eq!(
            selected_browser_query("sCRIPts.CompareMethod", alias).unwrap(),
            (None, "CompareMethod", None)
        );
        assert_eq!(
            selected_browser_query("École.CompareMethod.TextCompare", Some("école")).unwrap(),
            (None, "CompareMethod", Some("TextCompare"))
        );
        assert_eq!(
            selected_browser_query("Scripting.CompareMethod.TextCompare", None).unwrap(),
            (Some("Scripting"), "CompareMethod", Some("TextCompare"))
        );
        assert!(selected_browser_query("Foreign.CompareMethod.TextCompare", alias).is_err());
        assert!(selected_browser_query("Scripts.CompareMethod.TextCompare.More", alias).is_err());
        assert!(selected_browser_query("Scripts..TextCompare", alias).is_err());
    }

    #[cfg(windows)]
    #[test]
    fn vba_registered_coclass_binds_the_saved_alias_and_activates_through_new() {
        use super::super::writer::{create_workbook_project, edit_references};
        let project = create_workbook_project("", "ThisWorkbook", &[]).unwrap();
        let bytes = edit_references(project, &super::Edit::AddRegistered {
            name: "XmlTools".into(),
            libid: format!(r"*\G{}#6.0#0##Microsoft XML", super::MSXML6_GUID),
        }).unwrap();
        let bindings = super::automation_classes(&bytes);
        let class = bindings.iter().find(|binding| {
            binding.name.starts_with("XmlTools.") && binding.program_id.eq_ignore_ascii_case("Msxml2.MXNamespaceManager.6.0")
        }).expect("registered MSXML namespace manager");
        let code = format!(r#"
Sub Probe()
    Dim ns As {0}
    Set ns = New {0}
    ns.declarePrefix "p", "urn:book"
    Debug.Print ns.getURI("p")
End Sub
"#, class.name);
        let mut runner = super::super::WorkbookMacro::load_with_bindings(&code, &[], &bindings).unwrap();
        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result = runner.invoke(&mut document, sheet, "Probe", &[]).unwrap();
        assert_eq!(result.immediate_output, ["urn:book"]);
        assert!(super::super::WorkbookMacro::load_with_bindings(
            &code.replace("XmlTools.", "WrongLibrary."), &[], &bindings,
        ).is_err());
    }

    #[test]
    fn vba_msxml_node_types_require_the_recorded_version_and_follow_the_project_alias() {
        use super::super::{completion::EditorCompletions, writer::{create_workbook_project, edit_references}};
        let project = create_workbook_project("", "ThisWorkbook", &[]).unwrap();
        let provider = EditorCompletions::default();
        for version in ["6.1", "6.0"] {
            let bytes = edit_references(project.clone(), &super::Edit::AddRegistered {
                name: "XmlTools".into(),
                libid: format!(r"*\G{}#{version}#0##Microsoft XML", super::MSXML6_GUID),
            }).unwrap();
            provider.set_reference_types(super::startup_reference_enums(&bytes));
            let bindings = provider.reference_bindings();
            assert_eq!(bindings.enums.contains("xmltools.domnodetype"), version == "6.0");
            assert!(!bindings.enums.contains("msxml2.domnodetype"));
            if version == "6.0" {
                assert_eq!(bindings.longs.get("node_document"), Some(&9));
                assert_eq!(bindings.longs.get("xmltools.domnodetype.node_cdata_section"), Some(&4));
            } else {
                assert!(!bindings.longs.contains_key("node_document"));
            }
        }
    }

    #[test]
    fn vba_scripting_reference_exports_typed_constants_under_the_recorded_alias() {
        use super::{Edit, startup_reference_enums};
        use crate::vba_inspector::{
            Module, ModuleKind, compile_workbook_module_with_references,
            completion::EditorCompletions,
            writer::{create_workbook_project, edit_references},
        };
        let source = r#"Option Explicit
Sub Check()
    Dim mode As Scripts.IOMode
    mode = Scripts.IOMode.ForReading Or ForAppending
    Debug.Print mode, Tristate.TristateUseDefault, Scripts.Compressed, Scripts.StdErr
End Sub"#;
        let project = create_workbook_project(source, "ThisWorkbook", &[]).unwrap();
        let editor = EditorCompletions::default();
        editor.set_reference_types(startup_reference_enums(&project));
        assert!(!editor.reference_bindings().longs.contains_key("forreading"));
        let bytes = edit_references(project, &Edit::AddRegistered {
            name: "Scripts".into(),
            libid: r"*\G{420B2830-E718-11CF-893D-00A0C9054228}#1.0#0#C:\Windows\System32\scrrun.dll#Microsoft Scripting Runtime".into(),
        }).unwrap();
        editor.set_reference_types(startup_reference_enums(&bytes));
        let bindings = editor.reference_bindings();
        assert!(bindings.enums.contains("scripts.iomode"));
        assert!(!bindings.enums.contains("scripting.iomode"));
        let modules = [Module {
            name: "Runner".into(), kind: ModuleKind::Standard, source: source.into(),
            draft: None, read_only: false, design: None, form_objects: None,
            code_page: 1252, compiler_constants: Default::default(),
        }];
        let mut runner = compile_workbook_module_with_references(&modules, 0, &[], bindings).unwrap();
        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result = runner.invoke(&mut document, sheet, "Check", &[]).unwrap();
        assert_eq!(result.immediate_output, ["9\t-2\t2048\t2"]);
    }

    #[cfg(windows)]
    #[test]
    fn selected_reference_browser_loads_the_registered_library_for_its_alias() {
        use super::{Edit, choices, inspect_registered_types};
        use crate::vba_inspector::writer::{create_workbook_project, edit_references};

        let project = create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[]).unwrap();
        let index = choices(&project).unwrap().len();
        let bytes = edit_references(
            project,
            &Edit::AddRegistered {
                name: "Scripts".into(),
                libid: r"*\G{420B2830-E718-11CF-893D-00A0C9054228}#1.0#0#C:\Windows\System32\scrrun.dll#Microsoft Scripting Runtime".into(),
            },
        )
        .unwrap();
        let browser =
            inspect_registered_types(&bytes, Some(index), "Scripts.CompareMethod.TextCompare")
                .unwrap();
        assert!(
            browser
                .message
                .starts_with("Scripts.CompareMethod.TextCompare\n")
        );
        let unqualified = inspect_registered_types(&bytes, None, "CompareMethod.TextCompare").unwrap();
        assert_eq!(unqualified.message, browser.message);
        for query in ["TextCompare", "Scripts.TextCompare"] {
            let direct = inspect_registered_types(&bytes, Some(index), query).unwrap();
            assert_eq!(direct.message, browser.message);
            assert_eq!(direct.catalog_type.unwrap().priority, index);
        }
        assert!(browser.message.contains("As Long = 1"));
        assert!(
            inspect_registered_types(&bytes, Some(index), "Other.CompareMethod.TextCompare")
                .is_err()
        );
    }

    #[test]
    fn browser_targets_one_member_without_discarding_type_metadata() {
        use super::{BrowserResult, CatalogLibraryId, CatalogMember, CatalogType, browser_query};
        use lsp_types::CompletionItemKind;

        assert_eq!(browser_query("", true).unwrap(), ("", None));
        assert_eq!(
            browser_query("CompareMethod.TextCompare", true).unwrap(),
            ("CompareMethod", Some("TextCompare"))
        );
        assert_eq!(
            browser_query("Scripting.CompareMethod", false).unwrap(),
            ("Scripting.CompareMethod", None)
        );
        assert_eq!(
            browser_query("Scripting.CompareMethod.TextCompare", false).unwrap(),
            ("Scripting.CompareMethod", Some("TextCompare"))
        );
        for input in [
            "",
            "Scripting..Member",
            "Scripting.Type.",
            "One.Two.Three.Four",
        ] {
            assert!(browser_query(input, false).is_err());
        }
        let mut browser = BrowserResult {
            related: Vec::new(),
            message: "Type detail".into(),
            catalog_type: Some(CatalogType {
                library: "Scripts".into(),
                name: "CompareMethod".into(),
                priority: 1,
                enumeration: true,
                object_type: false,
                library_id: CatalogLibraryId {
                    guid: 1,
                    major: 1,
                    minor: 0,
                    lcid: 0,
                },
                members: vec![CatalogMember {
                    name: "TextCompare".into(),
                    detail: "Const As Long = 1".into(),
                    kind: CompletionItemKind::CONSTANT,
                    result: None,
                    enum_value: Some(1),
                }],
            }),
        };
        assert!(browser.focus_member("Text").is_err());
        assert_eq!(browser.message, "Type detail");
        browser.focus_member("textCOMPARE").unwrap();
        assert_eq!(
            browser.message,
            "Scripts.CompareMethod.TextCompare\nConst As Long = 1"
        );
        assert_eq!(browser.catalog_type.unwrap().members.len(), 1);
    }

    #[test]
    fn vba_stdole_enums_track_the_reference_when_removed_and_reloaded() {
        use crate::vba_inspector::{
            completion::EditorCompletions,
            writer::{create_workbook_project, edit_references},
        };
        let project = create_workbook_project("", "ThisWorkbook", &[]).unwrap();
        let removed = edit_references(project.clone(), &super::Edit::Remove(2)).unwrap();
        let provider = EditorCompletions::default();
        for bytes in [&project, &removed, &project] {
            provider.set_reference_types(super::startup_reference_enums(bytes));
            let bindings = provider.reference_bindings();
            let present = super::has_stdole(bytes).unwrap();
            assert_eq!(bindings.enums.contains("stdole.loadpictureconstants"), present);
            for (name, value) in [
                ("stdole.loadpictureconstants.default", 0),
                ("stdole.monochrome", 1),
                ("loadpictureconstants.vgacolor", 2),
                ("stdole.loadpictureconstants.color", 4),
                ("stdole.ole_tristate.gray", 2),
            ] {
                assert_eq!(bindings.longs.get(name).copied(), present.then_some(value), "{name}");
            }
        }

        use crate::vba_inspector::{Module, ModuleKind, compile_workbook_module_with_references};
        let source = r#"Option Explicit
Sub Probe()
    Dim depth As stdole.LoadPictureConstants, Color As Long
    Color = 99
    depth = stdole.LoadPictureConstants.Color
    Debug.Print depth, Color, stdole.OLE_TRISTATE.Gray, LoadPictureConstants.VgaColor
End Sub"#;
        let modules = [Module {
            name: "Runner".into(), kind: ModuleKind::Standard, source: source.into(),
            draft: None, read_only: false, design: None, form_objects: None,
            code_page: 1252, compiler_constants: Default::default(),
        }];
        let mut runner = compile_workbook_module_with_references(
            &modules, 0, &[], provider.reference_bindings(),
        ).unwrap();
        let mut doc = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = doc.presentation().slides[0].id;
        let result = runner.invoke(&mut doc, sheet, "Probe", &[]).unwrap();
        assert_eq!(result.immediate_output, ["4\t99\t2\t2"]);
    }

    #[test]
    fn vba_removed_stdole_no_longer_exports_loadpicture() {
        use crate::vba_inspector::writer::{create_workbook_project, edit_references};
        use ibis_formats::{Kind, blank_file, open};
        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = ibis_doc_model::Document::new(blank.presentation.clone());
        let sheet = document.presentation().slides[0].id;
        let source = r#"Sub Probe()
    Dim p As Object
    On Error Resume Next
    Set p = stdole.LoadPicture()
    Debug.Print Err.Number, TypeName(p)
End Sub"#;
        let mut runner = crate::vba_host::WorkbookMacro::load(source).unwrap();
        for remove in [false, true, false] {
            let bytes = blank
                .source
                .save_with_new_workbook_vba_project(&blank.presentation, |name, sheets| {
                    let project = create_workbook_project(source, name, sheets)
                        .map_err(ibis_formats::Error::new)?;
                    if remove {
                        edit_references(project, &super::Edit::Remove(2))
                            .map_err(ibis_formats::Error::new)
                    } else {
                        Ok(project)
                    }
                })
                .unwrap();
            runner.set_workbook_source(Some(std::sync::Arc::new(open(bytes).unwrap().source)));
            let result = runner.invoke(&mut document, sheet, "Probe", &[]);
            if remove {
                assert!(
                    matches!(result, Err(crate::vba_host::WorkbookMacroError::Runtime(e)) if e.number == 35)
                );
            } else {
                assert_eq!(result.unwrap().immediate_output, ["0\tPicture"]);
            }
        }
    }

    #[test]
    fn implicit_excel_host_references_are_protected_without_writing_dir_records() {
        use crate::vba_inspector::writer::create_workbook_project;

        let book = create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[]).unwrap();
        // A project can remove both optional defaults while retaining the native host.
        let book = [3, 2].into_iter().fold(book, |project, index| {
            crate::vba_inspector::writer::edit_references(project, &super::Edit::Remove(index))
                .unwrap()
        });
        let mut directory = super::read_directory(&book).unwrap();
        let original = directory.clone();
        assert!(
            ReferenceDirectory::read_records(&directory)
                .unwrap()
                .entries
                .is_empty()
        );
        let choices = super::choices(&book).unwrap();
        assert_eq!(choices.len(), 2);
        for (index, name) in ["1. VBA", "2. Excel"].into_iter().enumerate() {
            assert_eq!(choices[index].name, name);
            assert!(!choices[index].remove);
            assert!(!choices[index].move_up && !choices[index].move_down);
            assert!(super::apply(&mut directory, &super::Edit::Remove(index)).is_err());
        }
        assert_eq!(directory, original);
    }

    #[test]
    fn protects_a_control_library_referenced_only_by_its_binary_original_guid() {
        use super::{Edit, apply, push_record, read_directory};
        use crate::vba_inspector::writer::create_workbook_project;

        let project = create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[]).unwrap();
        let mut directory = read_directory(&project).unwrap();
        let registered =
            r"*\G{01234567-89AB-CDEF-1098-76543210ABCD}#1.0#0#C:\Controls.dll#Controls";
        let unrelated = r"*\G{22222222-2222-2222-2222-222222222222}#1.0#0#C:\Other.dll#Other";
        let first = ReferenceDirectory::read(&directory).unwrap().entries.len();
        for (name, libid) in [("Original", registered), ("Other", unrelated)] {
            apply(
                &mut directory,
                &Edit::AddRegistered {
                    name: name.into(),
                    libid: libid.into(),
                },
            )
            .unwrap();
        }
        let mut control = Vec::new();
        let twiddled = r"*\G{00000000-0000-0000-0000-000000000000}#0.0#0##";
        let extended = r"*\G{11111111-1111-1111-1111-111111111111}#1.0#0#C:\Project.xlsm#Extended";
        let prefix = |id: &str| (id.len() as u32).to_le_bytes();
        let mut payload = Vec::new();
        payload.extend(prefix(twiddled));
        payload.extend(twiddled.as_bytes());
        payload.extend([0; 6]);
        push_record(&mut control, 0x2f, &payload);
        payload.clear();
        payload.extend(prefix(extended));
        payload.extend(extended.as_bytes());
        payload.extend([0; 6]);
        payload.extend([
            0x67, 0x45, 0x23, 0x01, 0xab, 0x89, 0xef, 0xcd, 0x10, 0x98, 0x76, 0x54, 0x32, 0x10,
            0xab, 0xcd,
        ]);
        payload.extend(1u32.to_le_bytes());
        push_record(&mut control, 0x30, &payload);
        let pos = ReferenceDirectory::read(&directory).unwrap().end;
        directory.splice(pos..pos, control.clone());
        let before = directory.clone();
        let choices = ReferenceDirectory::read(&before).unwrap().choices();
        assert!(!choices[first].remove);
        assert!(choices[first].move_down);
        assert!(choices[first + 1].remove);
        assert!(!choices[first + 1].move_down);
        assert!(!choices[first + 2].remove);
        assert!(apply(&mut directory, &Edit::Remove(first)).is_err());
        assert_eq!(directory, before);
        apply(&mut directory, &Edit::Remove(first + 1)).unwrap();
        let parsed = ReferenceDirectory::read(&directory).unwrap();
        assert_eq!(
            &directory[parsed.entries.last().unwrap().record.clone()],
            control
        );
    }

    #[test]
    fn reorders_optional_references_without_changing_their_records() {
        use super::{Edit, apply, read_directory};
        use crate::vba_inspector::writer::{create_workbook_project, edit_references};

        let project = create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[]).unwrap();
        // A project can remove both optional defaults while retaining the native host.
        let project = [3, 2].into_iter().fold(project, |project, index| {
            crate::vba_inspector::writer::edit_references(project, &super::Edit::Remove(index))
                .unwrap()
        });
        let mut project = project;
        assert!(edit_references(project.clone(), &Edit::AddRegistered {
            name: "VBA".into(),
            libid: r"*\G{000204EF-0000-0000-C000-000000000046}#4.2#0#C:\VBE7.dll#Visual Basic For Applications".into(),
        }).is_err());
        let original = super::inspect(&project).unwrap().len();
        for (name, suffix) in [("First", '1'), ("Écriture", '2')] {
            project = edit_references(project, &Edit::AddRegistered {
                name: name.into(),
                libid: format!(r"*\G{{00000000-0000-0000-0000-00000000000{suffix}}}#1.0#0#C:\{name}.dll#{name}"),
            }).unwrap();
        }
        let before = read_directory(&project).unwrap();
        let choices_before = super::choices(&project).unwrap();
        assert!(!choices_before[original - 1].remove);
        assert!(!choices_before[original - 1].move_down);
        assert!(!choices_before[original].move_up);
        assert!(choices_before[original].move_down && choices_before[original].remove);
        assert!(choices_before[original + 1].move_up && choices_before[original + 1].remove);
        assert!(!choices_before[original + 1].move_down);
        let records = |directory: &[u8]| {
            ReferenceDirectory::read(directory)
                .unwrap()
                .entries
                .into_iter()
                .map(|entry| directory[entry.record].to_vec())
                .collect::<Vec<_>>()
        };
        let mut expected = records(&before);
        expected.swap(original, original + 1);
        let moved = edit_references(project, &Edit::MoveUp(original + 1)).unwrap();
        let choices_after = super::choices(&moved).unwrap();
        assert_eq!(
            choices_after[original].name,
            format!("{}. Écriture", original + 1)
        );
        assert_eq!(
            choices_after[original].detail,
            choices_before[original + 1].detail
        );
        assert_eq!(
            choices_after[original + 1].detail,
            choices_before[original].detail
        );
        let mut directory = read_directory(&moved).unwrap();
        assert_eq!(records(&directory), expected);
        apply(&mut directory, &Edit::MoveDown(original)).unwrap();
        assert_eq!(directory, before);
        for edit in [
            Edit::MoveUp(0),
            Edit::MoveDown(original + 1),
            Edit::MoveDown(usize::MAX),
        ] {
            assert!(apply(&mut directory, &edit).is_err());
            assert_eq!(directory, before);
        }
        assert!(apply(&mut directory, &Edit::MoveUp(original)).is_err());
        assert_eq!(directory, before);
    }

    #[test]
    fn saves_and_removes_external_project_references_without_rewriting_their_paths() {
        use super::{Cursor, Edit, choices, push_record, read_directory};
        use crate::vba_inspector::writer::{compress, create_workbook_project, edit_references};
        use std::io::Write;

        let project = create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[]).unwrap();
        let project = edit_references(project, &Edit::AddRegistered {
            name: "OptionalLibrary".into(),
            libid: r"*\G{01234567-89AB-CDEF-1098-76543210ABCD}#1.0#0#C:\OptionalLibrary.dll#OptionalLibrary".into(),
        }).unwrap();
        let mut original = read_directory(&project).unwrap();
        let references = ReferenceDirectory::read(&original).unwrap();
        let registered_index = references.entries.len() - 1;
        let external_index = registered_index + 1;
        let paths = [r"*\CC:\WorkbookProbes\Shared.xlsm", r"*\C..\Shared.xlsm"];
        let mut record = Vec::new();
        push_record(&mut record, 0x16, b"Shared");
        let unicode: Vec<_> = "Shared".encode_utf16().flat_map(u16::to_le_bytes).collect();
        push_record(&mut record, 0x3e, &unicode);
        let mut payload = Vec::new();
        for path in paths {
            payload.extend_from_slice(&(path.len() as u32).to_le_bytes());
            payload.extend_from_slice(path.as_bytes());
        }
        payload.extend_from_slice(&2u32.to_le_bytes());
        payload.extend_from_slice(&13u16.to_le_bytes());
        push_record(&mut record, 0x0e, &payload);
        original.splice(references.end..references.end, record.clone());
        let mut file = cfb::CompoundFile::open(Cursor::new(project)).unwrap();
        file.create_stream("/VBA/dir")
            .unwrap()
            .write_all(&compress(&original))
            .unwrap();
        let project = file.into_inner().into_inner();
        let before = choices(&project).unwrap();
        assert!(before[external_index].move_up && before[external_index].remove);
        assert!(!before[external_index].move_down);
        assert!(before[external_index].detail.contains(paths[0]));
        assert!(before[external_index].detail.contains(paths[1]));
        assert!(before[external_index].detail.contains("2.13"));

        let moved = edit_references(project.clone(), &Edit::MoveUp(external_index)).unwrap();
        let moved_directory = read_directory(&moved).unwrap();
        let moved_references = ReferenceDirectory::read(&moved_directory).unwrap();
        let external = &moved_references.entries[registered_index];
        assert_eq!(&moved_directory[external.record.clone()], record);
        assert_eq!(
            choices(&moved).unwrap()[registered_index].detail,
            before[external_index].detail
        );

        let removed = edit_references(moved, &Edit::Remove(registered_index)).unwrap();
        let remaining = choices(&removed).unwrap();
        assert_eq!(remaining.len(), external_index);
        assert_eq!(
            remaining[registered_index].detail,
            before[registered_index].detail
        );
        assert_eq!(read_directory(&project).unwrap(), original);
    }

    #[test]
    fn vba_registered_enum_catalog_extends_portable_members_and_keeps_reference_priority() {
        let project = crate::vba_inspector::writer::create_workbook_project(
            "Sub Main()\nEnd Sub",
            "ThisWorkbook",
            &[],
        )
        .unwrap();
        let directory = super::read_directory(&project).unwrap();
        let parsed = ReferenceDirectory::read(&directory).unwrap();
        let mut types = super::portable_reference_enums(&parsed);
        let visible = types
            .iter()
            .find(|kind| kind.name == "XlSheetVisibility")
            .unwrap();
        let member = |name: &str, value| super::CatalogMember {
            name: name.into(),
            detail: format!("Const {name} As Long = {value}"),
            kind: lsp_types::CompletionItemKind::ENUM_MEMBER,
            result: None,
            enum_value: Some(value),
        };
        let mut registered = visible.clone();
        registered.name = registered.name.to_lowercase();
        registered.members = vec![member("XLSHEETVISIBLE", -2), member("xlNewMember", 17)];
        let mut other_library = registered.clone();
        other_library.priority += 1;
        other_library.library = "Other".into();
        super::merge_registered_enums(&mut types, vec![registered, other_library]);
        let visible = types
            .iter()
            .find(|kind| kind.name == "XlSheetVisibility")
            .unwrap();
        assert_eq!(visible.members.len(), 4);
        assert_eq!(
            visible
                .members
                .iter()
                .find(|m| m.name == "xlSheetVisible")
                .unwrap()
                .enum_value,
            Some(-1)
        );
        assert_eq!(
            visible
                .members
                .iter()
                .find(|m| m.name == "xlNewMember")
                .unwrap()
                .enum_value,
            Some(17)
        );
        let other = types.iter().find(|kind| kind.library == "Other").unwrap();
        assert_eq!(other.members.len(), 2);
        assert!(visible.priority < other.priority);
    }

    #[test]
    fn vba_type_search_binds_the_original_registered_forms_library() {
        use super::{Edit, apply, ensure_forms_reference, find_registered_type, read_directory};
        use crate::vba_inspector::writer::create_workbook_project;

        let project = create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[]).unwrap();
        let mut directory = read_directory(&project).unwrap();
        let first = ReferenceDirectory::read(&directory).unwrap().entries.len();
        ensure_forms_reference(&mut directory).unwrap();
        apply(
            &mut directory,
            &Edit::AddRegistered {
                name: "Later".into(),
                libid: r"*\G{01234567-89AB-CDEF-1098-76543210ABCD}#1.0#0##Later".into(),
            },
        )
        .unwrap();
        let parsed = ReferenceDirectory::read(&directory).unwrap();
        let entries = &parsed.entries[first..];
        let control = &entries[0];
        assert_eq!(control.kind, 0x2f);
        let original = control.catalog_identity().unwrap();
        assert_eq!(original.guid, "{0D452EE1-E08F-101A-852E-02608C4D0BB4}");
        assert_eq!((original.major, original.minor, original.lcid), (2, 0, 0));
        #[cfg(windows)]
        assert!(parsed.choices()[first].browse);
        let lookup =
            |library: super::LibraryId<'_>, expected: Option<&str>, name: &str, priority| {
                assert!(expected.is_none());
                assert_eq!(name, "TextBox");
                if priority == 0 {
                    assert_eq!(library, original);
                }
                Ok(Some(priority))
            };
        assert_eq!(find_registered_type(entries, "TextBox", lookup).unwrap(), 0);
        assert_eq!(
            find_registered_type(entries, "msforms.TextBox", lookup).unwrap(),
            0
        );
        assert_eq!(
            find_registered_type(entries, "Later.TextBox", lookup).unwrap(),
            1
        );

        let unregistered_control = super::Reference {
            name: control.name.clone(),
            identifier: r"*\G{11111111-1111-1111-1111-111111111111}#2.0#0#C:\Workbook.exd#Extended"
                .into(),
            record: control.record.clone(),
            kind: control.kind,
            control_library: control.control_library,
        };
        assert!(unregistered_control.catalog_identity().is_none());
        assert!(
            find_registered_type::<()>(&[unregistered_control], "TextBox", |_, _, _, _| {
                panic!("A design-time generated identifier must not be sent to the registry")
            })
            .is_err()
        );
    }

    #[test]
    fn vba_type_search_honors_reference_precedence_and_qualification() {
        use super::{Edit, apply, find_registered_type, read_directory};
        use crate::vba_inspector::writer::create_workbook_project;

        let project = create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[]).unwrap();
        let mut directory = read_directory(&project).unwrap();
        let reference_count = ReferenceDirectory::read(&directory).unwrap().entries.len();
        for (name, suffix) in [("First", '1'), ("SÉcond", '2')] {
            apply(
                &mut directory,
                &Edit::AddRegistered {
                    name: name.into(),
                    libid: format!(r"*\G{{00000000-0000-0000-0000-00000000000{suffix}}}#1.0#0#C:\{name}.dll#{name}"),
                },
            )
            .unwrap();
        }
        let find = |directory: &[u8], query, broken| {
            let parsed = ReferenceDirectory::read(directory).unwrap();
            let added = &parsed.entries[reference_count..];
            find_registered_type(added, query, |library, name, item, _| {
                assert!(name.is_none());
                let is_first = library.guid.ends_with("1}");
                if is_first && broken {
                    return Err("Unregistered library".into());
                }
                let name = if is_first { "First" } else { "Second" };
                Ok(
                    (item.eq_ignore_ascii_case("Flag") || (!is_first && item == "SecondOnly"))
                        .then(|| name.to_owned()),
                )
            })
        };
        assert_eq!(find(&directory, "Flag", false).unwrap(), "First");
        assert_eq!(find(&directory, "sécond.FLAG", true).unwrap(), "Second");
        assert_eq!(find(&directory, "SecondOnly", false).unwrap(), "Second");
        assert!(
            find(&directory, "Missing", false)
                .unwrap_err()
                .contains("not found")
        );
        assert!(find(&directory, "First.", false).is_err());
        assert!(
            find(&directory, "Flag", true)
                .unwrap_err()
                .contains("Unregistered library")
        );
        apply(&mut directory, &Edit::MoveUp(reference_count + 1)).unwrap();
        assert_eq!(find(&directory, "Flag", true).unwrap(), "Second");
        assert_eq!(find(&directory, "FIRST.Flag", false).unwrap(), "First");
    }

    #[test]
    #[ignore = "requires an Excel-authored VBA workbook"]
    fn reads_reference_names_and_library_identifiers_from_excel() {
        let path = std::env::var_os("IBIS_VBA_INSPECT_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let project = workbook
            .source
            .workbook_vba_project(super::super::MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let references = super::inspect(&project).unwrap();
        assert!(
            references.iter().any(|entry| {
                entry
                    .to_ascii_uppercase()
                    .contains("{000204EF-0000-0000-C000-000000000046}")
            }),
            "{references:?}"
        );
    }

    #[test]
    #[ignore = "requires an Excel-authored workbook with a UserForm"]
    fn reads_forms_library_from_excel() {
        let path = std::env::var_os("IBIS_VBA_FORM_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let project = workbook
            .source
            .workbook_vba_project(super::super::MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let references = super::inspect(&project).unwrap();
        assert!(
            references.iter().any(|entry| entry.starts_with("MSForms:")),
            "{references:?}"
        );
    }

    #[test]
    fn vba_forms_designer_reference_is_added_once_and_protected() {
        use super::{Edit, apply, read_directory};
        use crate::vba_inspector::writer::{append_blank_form, create_workbook_project};

        let workbook = create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[]).unwrap();
        let first = append_blank_form(workbook).unwrap();
        let status = super::resolution_report(&first).unwrap();
        for library in ["VBA", "Excel", "MSForms"] {
            assert!(status.iter().any(|(name, status)| {
                name.ends_with(library) && *status == "xlsx.vba-reference-status-builtin"
            }), "{status:?}");
        }
        let second = append_blank_form(first.clone()).unwrap();
        let mut directory = read_directory(&second).unwrap();
        let references = ReferenceDirectory::read_records(&directory).unwrap();
        assert_eq!(references.entries.len(), 3);
        let forms = &references.entries[2];
        assert_eq!(forms.name.as_deref(), Some("MSForms"));
        assert_eq!(forms.kind, 0x2f);
        let original = read_directory(&first).unwrap();
        let original = ReferenceDirectory::read_records(&original).unwrap();
        assert_eq!(forms.identifier, original.entries[2].identifier);
        assert!(apply(&mut directory, &Edit::Remove(4)).is_err());
        let compound = cfb::CompoundFile::open(std::io::Cursor::new(second)).unwrap();
        for name in ["/UserForm1", "/UserForm2"] {
            assert_eq!(
                *compound.entry(name).unwrap().clsid(),
                uuid::uuid!("C62A69F0-16DC-11CE-9E98-00AA00574A4F")
            );
        }
    }

    #[cfg(windows)]
    #[test]
    #[ignore = "requires the registered Microsoft Forms 2.0 library from Office"]
    fn vba_registered_msforms_control_reference_browses_members_and_enums() {
        use crate::vba_inspector::writer::{append_blank_form, create_workbook_project};

        let project = create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[]).unwrap();
        let project = append_blank_form(project).unwrap();
        let forms_index = super::choices(&project)
            .unwrap()
            .iter()
            .position(|entry| entry.name.ends_with(" MSForms"))
            .unwrap();
        let property = super::inspect_registered_types(&project, Some(forms_index), "MSForms.TextBox.Font")
            .unwrap();
        assert!(property.message.contains("Property Get Font"), "{}", property.message);

        let border_style = super::inspect_registered_types(&project, Some(forms_index), "MSForms.fmBorderStyle")
            .unwrap()
            .catalog_type
            .expect("MSForms.fmBorderStyle from registered metadata");
        assert_eq!(border_style.priority, forms_index);
        assert!(border_style.members.iter().any(|member| {
            member.name.eq_ignore_ascii_case("fmBorderStyleSingle") && member.enum_value == Some(1)
        }));
    }

    #[test]
    fn vba_forms_reference_reuses_existing_library_identity() {
        use super::{Edit, apply, ensure_forms_reference, read_directory};
        use crate::vba_inspector::writer::create_workbook_project;

        let workbook = create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[]).unwrap();
        let mut directory = read_directory(&workbook).unwrap();
        let libid = r"*\G{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0#C:\Forms\FM20.DLL#Forms";
        apply(
            &mut directory,
            &Edit::AddRegistered {
                name: "MyForms".into(),
                libid: libid.into(),
            },
        )
        .unwrap();
        ensure_forms_reference(&mut directory).unwrap();
        let references = ReferenceDirectory::read_records(&directory).unwrap();
        assert_eq!(references.entries.len(), 3);
        assert_eq!(references.entries[2].name.as_deref(), Some("MyForms"));
        assert_eq!(references.entries[2].identifier, libid);
        assert_eq!(references.entries[2].kind, 0x2f);
        let catalog = super::portable_reference_enums(&ReferenceDirectory::read(&directory).unwrap());
        let completion = super::super::completion::EditorCompletions::default();
        completion.set_reference_types(catalog);
        let bindings = completion.reference_bindings();
        assert!(bindings.enums.contains("myforms.fmcycle"));
        assert_eq!(bindings.longs.get("myforms.fmcycle.fmcyclecurrentform"), Some(&2));
        assert_eq!(bindings.longs.get("excel.xlsheetvisibility.xlsheetveryhidden"), Some(&2));
        assert!(!bindings.enums.contains("msforms.fmcycle"));
        for (enum_name, member, value) in [
            ("fmTextAlign", "fmTextAlignCenter", 2),
            ("fmTabOrientation", "fmTabOrientationRight", 3),
            ("fmTabStyle", "fmTabStyleNone", 2),
            ("fmPictureAlignment", "fmPictureAlignmentBottomRight", 4),
            ("fmPictureSizeMode", "fmPictureSizeModeZoom", 3),
            ("fmListStyle", "fmListStyleOption", 1),
            ("fmMultiSelect", "fmMultiSelectExtended", 2),
        ] {
            let qualified = format!("MyForms.{enum_name}").to_ascii_lowercase();
            assert!(bindings.enums.contains(&qualified));
            assert_eq!(bindings.longs.get(&format!("{qualified}.{}", member.to_ascii_lowercase())), Some(&value));
        }
        let mut runner = crate::vba_host::WorkbookMacro::load(
            "Sub Main()\nDebug.Print MyForms.fmPictureSizeMode.fmPictureSizeModeZoom, MyForms.fmListStyleOption\nEnd Sub",
        ).unwrap();
        runner.set_reference_constants(bindings.longs);
        let mut book = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = book.presentation().slides[0].id;
        let result = runner.invoke(&mut book, sheet, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["3\t1"]);
    }

    #[test]
    fn vba_forms_reference_binds_control_and_event_enums_in_a_saved_macro() {
        use ibis_doc_model::{CellValue, Document};
        use ibis_formats::{Kind, blank_file, open};

        use super::super::writer::{append_blank_form, create_workbook_project, edit_references};

        const SOURCE: &str = r#"
Option Explicit

Public Sub Auto_Open()
    Const Border As Long = FormsLib.fmBorderStyle.fmBorderStyleSingle
    Dim Direction As FormsLib.fmOrientation
    Dim InputMode As fmIMEMode
    Direction = fmOrientationAuto
    InputMode = FormsLib.fmIMEModeHiragana
    Range("A1").Value2 = Border
    Range("B1").Value2 = Direction
    Range("C1").Value2 = InputMode
    Range("D1").Value2 = DropAction(fmShiftMask Or FormsLib.fmCtrlMask)
    Range("E1").Value2 = FormsLib.fmPicturePositionBelowCenter
End Sub

Private Function DropAction(ByVal Modifier As FormsLib.fmShiftState) As FormsLib.fmDropEffect
    If (Modifier And fmCtrlMask) <> 0 Then
        DropAction = FormsLib.fmDropEffect.fmDropEffectCopyOrMove
    Else
        DropAction = fmDropEffectNone
    End If
End Function
"#;

        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let bytes = workbook.source.save_with_new_workbook_vba_project(
            &workbook.presentation,
            |book, sheets| {
                let project = create_workbook_project(SOURCE, book, sheets)
                    .and_then(|project| {
                        assert!(!super::startup_reference_enums(&project).iter().any(|kind| {
                            kind.name.eq_ignore_ascii_case("fmOrientation")
                        }));
                        edit_references(project, &super::Edit::AddRegistered {
                            name: "FormsLib".into(),
                            libid: r"*\G{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0#C:\WorkbookProvided\FM20.DLL#Forms".into(),
                        })
                    })
                    .and_then(append_blank_form);
                project.map_err(ibis_formats::Error::new)
            },
        ).unwrap();
        let workbook = open(bytes).unwrap();
        let mut events = super::super::saved_workbook_events(&workbook.source).unwrap();
        let mut document = Document::new(workbook.presentation);
        let sheet = document.presentation().slides[0].id;
        events.run_open(&mut document, sheet).unwrap();
        let sheet = ibis_doc_model::sheet_calc::worksheet_by_id(document.presentation(), sheet).unwrap();
        for (col, value) in [1.0, -1.0, 4.0, 3.0, 10.0].into_iter().enumerate() {
            assert_eq!(sheet.cell(0, col as u32).unwrap().value, CellValue::Number(value));
        }
    }

    #[test]
    fn vba_forms_reference_binds_aliased_classes_to_live_controls() {
        use ibis_doc_model::{CellValue, Document};
        use ibis_formats::{Kind, blank_file, open};

        use super::super::{
            form::{ControlEdit, NewControl},
            writer::{append_blank_form, create_workbook_project, edit_form_controls, edit_references},
        };

        const SOURCE: &str = r#"
Option Explicit

Public Sub Auto_Open()
    Dim Box As FormsLib.TextBox
    Dim PageItem As FormsLib.Page
    Dim TabItem As FormsLib.Tab
    Load UserForm1
    Set Box = UserForm1.Controls("TextBox1")
    Box.Value = "typed"
    Set PageItem = UserForm1.MultiPage1.Pages(0)
    Set TabItem = UserForm1.TabStrip1.Tabs(0)
    Range("A1").Value2 = Box.Value
    Range("B1").Value2 = TypeOf Box Is FormsLib.Control
    Range("C1").Value2 = TypeOf PageItem Is FormsLib.Page
    Range("D1").Value2 = TypeOf PageItem Is Excel.Page
    Range("E1").Value2 = TypeOf TabItem Is FormsLib.Tab
    Range("F1").Value2 = TypeOf TabItem Is Excel.Tab
    Range("G1").Value2 = TypeOf PageItem Is FormsLib.Tab
    Range("H1").Value2 = TypeOf PageItem Is FormsLib.Control
    Unload UserForm1
End Sub
"#;

        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let bytes = workbook.source.save_with_new_workbook_vba_project(
            &workbook.presentation,
            |book, sheets| {
                let build = || {
                    let project = create_workbook_project(SOURCE, book, sheets)?;
                    let type_names = |project: &[u8]| {
                        super::automation_classes(project).into_iter()
                            .map(|binding| (binding.name, binding.object_type, binding.program_id))
                            .collect::<Vec<_>>()
                    };
                    assert!(type_names(&project).is_empty());
                    let other_library = edit_references(project.clone(), &super::Edit::AddRegistered {
                        name: "FormsLib".into(),
                        libid: r"*\G{11111111-1111-1111-1111-111111111111}#2.0#0##Other Library".into(),
                    })?;
                    assert!(type_names(&other_library).is_empty());
                    let registered = edit_references(project, &super::Edit::AddRegistered {
                        name: "FormsLib".into(),
                        libid: r"*\G{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0#C:\WorkbookProvided\FM20.DLL#Forms".into(),
                    })?;
                    let registered_types = type_names(&registered);
                    assert!(registered_types.contains(&("FormsLib.Page".into(), "MSForms.Page".into(), String::new())));
                    let mut project = append_blank_form(registered)?;
                    assert_eq!(type_names(&project), registered_types);
                    for kind in [NewControl::TextBox, NewControl::MultiPage, NewControl::TabStrip] {
                        project = edit_form_controls(project, "UserForm1", &ControlEdit::Append(kind))?;
                    }
                    Ok::<_, String>(project)
                };
                build().map_err(ibis_formats::Error::new)
            },
        ).unwrap();
        let workbook = open(bytes).unwrap();
        let mut events = super::super::saved_workbook_events(&workbook.source).unwrap();
        let mut document = Document::new(workbook.presentation);
        let sheet = document.presentation().slides[0].id;
        events.run_open(&mut document, sheet).unwrap();
        let sheet = ibis_doc_model::sheet_calc::worksheet_by_id(document.presentation(), sheet).unwrap();
        assert_eq!(sheet.cell(0, 0).unwrap().value, CellValue::Text("typed".into()));
        for (col, value) in [true, true, false, true, false, false, false].into_iter().enumerate() {
            assert_eq!(sheet.cell(0, (col + 1) as u32).unwrap().value, CellValue::Bool(value));
        }
    }

    #[test]
    fn vba_office_drawing_enums_drive_shape_formatting_with_a_saved_reference() {
        use ibis_doc_model::{CellValue, Document};
        use ibis_formats::{Kind, blank_file, open};

        use super::super::writer::create_workbook_project;

        const SOURCE: &str = r#"
Option Explicit

Public Sub Auto_Open()
    Const LineStyle As Long = Office.MsoLineDashStyle.msoLineDash
    Dim Figure As Shape
    Dim ShapeType As Office.MsoShapeType
    Dim FillType As MsoFillType
    Dim Theme As Office.MsoThemeColorIndex
    Dim ModelColor As Office.MsoColorType
    Set Figure = ActiveSheet.Shapes.AddShape(msoShapeRectangle, 0, 0, 100, 50)
    Figure.Line.DashStyle = LineStyle
    Figure.Fill.Solid
    ShapeType = Figure.Type
    FillType = Figure.Fill.Type
    Theme = Office.MsoThemeColorIndex.msoThemeColorBackground2
    ModelColor = msoColorTypeScheme
    Range("A1").Value2 = ShapeType
    Range("B1").Value2 = FillType
    Range("C1").Value2 = Figure.Line.DashStyle
    Range("D1").Value2 = Theme
    Range("E1").Value2 = ModelColor
    Range("F1").Value2 = Office.msoLinked3DModel
End Sub
"#;

        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let bytes = workbook.source.save_with_new_workbook_vba_project(
            &workbook.presentation,
            |book, sheets| {
                create_workbook_project(SOURCE, book, sheets)
                    .map_err(ibis_formats::Error::new)
            },
        ).unwrap();
        let workbook = open(bytes).unwrap();
        let mut events = super::super::saved_workbook_events(&workbook.source).unwrap();
        let mut document = Document::new(workbook.presentation);
        let sheet = document.presentation().slides[0].id;
        events.run_open(&mut document, sheet).unwrap();
        let sheet = ibis_doc_model::sheet_calc::worksheet_by_id(document.presentation(), sheet).unwrap();
        for (col, value) in [1.0, 1.0, 4.0, 16.0, 2.0, 31.0].into_iter().enumerate() {
            assert_eq!(sheet.cell(0, col as u32).unwrap().value, CellValue::Number(value));
        }
    }

    #[test]
    fn vba_office_drawing_enums_resolve_qualified_constants_in_a_standalone_macro() {
        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit

Sub Main()
    Const Dashed As Long = Office.MsoLineDashStyle.msoLineDashDot
    Dim FigureKind As Office.MsoShapeType
    FigureKind = Office.MsoShapeType.msoLinkedPicture
    Debug.Print Dashed, FigureKind, Office.msoFillGradient, msoThemeColorMixed
End Sub
"#;
        let result = crate::vba_host::run_workbook_macro(&mut document, sheet, source, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["5\t11\t3\t-2"]);
        assert_eq!(super::portable_office_enum_constant("MsoFillType.msoLineDash"), None);
    }

    #[test]
    fn vba_excel_reference_enumerations_bind_typed_locals_and_host_arguments() {
        let workbook = crate::vba_inspector::writer::create_workbook_project(
            "Sub Main()\nEnd Sub", "ThisWorkbook", &[],
        ).unwrap();
        let completion = super::super::completion::EditorCompletions::default();
        completion.set_reference_types(super::startup_reference_enums(&workbook));
        let bindings = completion.reference_bindings();
        assert!(bindings.enums.contains("excel.xlpagebreak"));
        let constants = crate::vba_host::workbook_compile_bindings()
            .with_library_enums(bindings.enums)
            .with_library_longs(bindings.longs.clone());
        let module = ibis_vba::parse_module_with_bindings(r#"
Sub Main()
    Dim calc As Excel.XlCalculation
    Dim ref As Excel.XlReferenceStyle
    Dim kind As Excel.XlFindLookIn
    Dim found As Range
    Dim direction As Excel.XlPageOrientation
    Dim paper As Excel.XlPaperSize
    Dim pageOrder As Excel.XlOrder
    Dim printedErrors As Excel.XlPrintErrors
    Dim breakType As Excel.XlPageBreak
    Dim linked As Excel.XlLinkType, theme As Excel.XlThemeColor
    Dim labelType As Excel.XlDataLabelsType
    calc = Excel.XlCalculation.xlCalculationManual
    ref = Excel.XlReferenceStyle.xlR1C1
    kind = Excel.XlFindLookIn.xlValues
    Application.Calculation = calc
    Range("B2").Value2 = 42
    Set found = Range("A1:C3").Find(What:=42, LookIn:=kind, SearchDirection:=Excel.XlSearchDirection.xlNext)
    Debug.Print Application.Calculation, found.Address(ReferenceStyle:=ref)
    direction = Excel.XlPageOrientation.xlLandscape
    paper = Excel.XlPaperSize.xlPaperA3
    pageOrder = Excel.XlOrder.xlOverThenDown
    printedErrors = Excel.XlPrintErrors.xlPrintErrorsDash
    breakType = Excel.XlPageBreak.xlPageBreakManual
    Rows(10).PageBreak = breakType
    With Worksheets(1).PageSetup
        .Orientation = direction
        .PaperSize = paper
        .Order = pageOrder
        .PrintErrors = printedErrors
        Debug.Print .Orientation, .Order, .PrintErrors, .PaperSize
    End With
    linked = Excel.XlLinkType.xlLinkTypeExcelLinks
    theme = Excel.XlThemeColor.xlThemeColorHyperlink
    labelType = Excel.XlDataLabelsType.xlDataLabelsShowBubbleSizes
    Range("H2").BorderAround ThemeColor:=theme
    Debug.Print IsEmpty(ThisWorkbook.LinkSources(Type:=linked)), Range("H2").Borders(xlEdgeTop).ThemeColor, labelType
End Sub
"#, &[], &[], &constants).unwrap();
        let mut runner = crate::vba_host::WorkbookMacro::load_parsed_with_bindings(&module, &[], &[]).unwrap();
        runner.set_reference_constants(bindings.longs);
        let mut book = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = book.presentation().slides[0].id;
        let result = runner.invoke(&mut book, sheet, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["-4135\tR2C2", "2\t2\t2\t8", "True\t11\t6"]);
        let ibis_doc_model::ShapeKind::Sheet(sheet) = &book.presentation().slides[0].shapes[0].kind else {
            panic!("expected a worksheet");
        };
        assert_eq!(sheet.print.row_breaks, [9]);
    }

    #[test]
    fn vba_excel_reference_enumerations_apply_qualified_paste_and_special_cells_arguments() {
        let workbook = crate::vba_inspector::writer::create_workbook_project(
            "Sub Main()\nEnd Sub",
            "ThisWorkbook",
            &[],
        )
        .unwrap();
        let completion = super::super::completion::EditorCompletions::default();
        completion.set_reference_types(super::startup_reference_enums(&workbook));
        let bindings = completion.reference_bindings();
        let constants = crate::vba_host::workbook_compile_bindings()
            .with_library_enums(bindings.enums)
            .with_library_longs(bindings.longs.clone());
        let module = ibis_vba::parse_module_with_bindings(
            r#"
Option Explicit
Sub Main()
    Const NumericConstants As Long = Excel.XlSpecialCellsValue.xlNumbers
    Dim pasteKind As Excel.XlPasteType
    Dim pasteOperation As Excel.XlPasteSpecialOperation
    Dim filterKind As Excel.XlAutoFilterOperator
    Dim selectionType As Excel.XlCellType
    Dim axisScale As Excel.XlScaleType
    Dim numericCell As Range
    pasteKind = Excel.XlPasteType.xlPasteValues
    pasteOperation = Excel.XlPasteSpecialOperation.xlPasteSpecialOperationAdd
    filterKind = Excel.XlAutoFilterOperator.xlFilterDynamic
    selectionType = Excel.XlCellType.xlCellTypeConstants
    axisScale = Excel.XlScaleType.xlScaleLogarithmic
    Range("A1").Value2 = 5
    Range("B1").Value2 = 2
    Range("B2").Value2 = "text"
    Range("A1").Copy
    Range("B1").PasteSpecial Paste:=pasteKind, Operation:=pasteOperation
    Set numericCell = Range("B1:B2").SpecialCells(Type:=selectionType, Value:=NumericConstants)
    Debug.Print numericCell.Address, numericCell.Value2, filterKind, axisScale
End Sub
"#,
            &[],
            &[],
            &constants,
        )
        .unwrap();
        let mut runner =
            crate::vba_host::WorkbookMacro::load_parsed_with_bindings(&module, &[], &[]).unwrap();
        runner.set_reference_constants(bindings.longs);
        let mut book =
            ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = book.presentation().slides[0].id;
        let result = runner.invoke(&mut book, sheet, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["$B$1\t7\t11\t-4133"]);
    }

    #[test]
    fn vba_excel_style_constants_compile_with_or_without_qualification() {
        let source = r#"
Option Explicit
Sub Main()
    Const NoLine As Long = Excel.Constants.xlNone
    Dim horizontal As Excel.XlHAlign, vertical As XlVAlign
    Dim pattern As Excel.XlPattern, line As XlLineStyle
    Dim general As Excel.Constants
    horizontal = Excel.XlHAlign.xlHAlignRight
    vertical = Excel.XlVAlign.xlVAlignBottom
    line = Excel.XlLineStyle.xlContinuous
    pattern = xlPatternLightUp
    general = xl3DBar
    Debug.Print NoLine, horizontal, vertical, line, pattern, general
    Debug.Print Excel.XlUnderlineStyle.xlUnderlineStyleDouble, Excel.XlOrientation.xlVertical
End Sub
"#;
        let mut book = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = book.presentation().slides[0].id;
        let result = crate::vba_host::run_workbook_macro(&mut book, sheet, source, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["-4142	-4152	-4107	1	14	-4099", "-4119	-4166"]);
        assert_eq!(super::portable_excel_enum_member("XlHAlign", "xlVAlignBottom"), None);
    }

    #[test]
    fn vba_excel_shift_and_sort_constants_bind_in_their_own_enumerations() {
        let source = r#"
Option Explicit
Sub Main()
    Dim ordering As Excel.XlSortOrder, policy As Excel.XlSortDataOption
    ordering = Excel.XlSortOrder.xlManual
    policy = Excel.XlSortDataOption.xlSortTextAsNumbers
    Debug.Print ordering, policy, Excel.XlSortMethod.xlStroke, Excel.XlSortOrientation.xlSortColumns
    Debug.Print Excel.XlInsertShiftDirection.xlShiftDown, Excel.XlDeleteShiftDirection.xlShiftToLeft
    Debug.Print Excel.XlSortOn.xlSortOnIcon, Excel.XlYesNoGuess.xlYes, Excel.XlInsertFormatOrigin.xlFormatFromRightOrBelow
End Sub
"#;
        let mut book = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = book.presentation().slides[0].id;
        let result = crate::vba_host::run_workbook_macro(&mut book, sheet, source, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["-4135\t1\t2\t1", "-4121\t-4159", "3\t1\t1"]);
        assert_eq!(super::portable_excel_enum_member("XlInsertShiftDirection", "xlShiftUp"), None);
    }

    #[test]
    fn vba_excel_reference_enumerations_resolve_in_standalone_macro() {
        let source = r#"
Option Explicit
Sub Main()
    Const Linear As Long = Excel.XlScaleType.xlScaleLinear
    Const WaterfallKind As Long = xlWaterfall
    Dim scale As Excel.XlScaleType
    Dim chartKind As Excel.XlChartType
    scale = Excel.XlScaleType.xlScaleLogarithmic
    chartKind = xlColumnClustered
    Debug.Print Linear, scale, chartKind, WaterfallKind, Excel.XlChartType.xlXYScatter
    Debug.Print Excel.XlAxisType.xlValue, Excel.XlAxisGroup.xlSecondary, Excel.XlAxisCrosses.xlAxisCrossesCustom
End Sub
"#;
        let mut book = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = book.presentation().slides[0].id;
        let result = crate::vba_host::run_workbook_macro(&mut book, sheet, source, "Main", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["-4132\t-4133\t51\t119\t-4169", "2\t2\t-4114"]
        );
        assert_eq!(super::portable_excel_enum_member("XlScaleType", "xlValue"), None);
    }

    #[test]
    fn vba_ado_enums_bind_aliased_references_in_a_saved_macro() {
        use ibis_doc_model::{CellValue, Document};
        use ibis_formats::{Kind, blank_file, open};

        use super::super::writer::{create_workbook_project, edit_references};

        const SOURCE: &str = r#"
Option Explicit

Public Sub Auto_Open()
    Const TextField As Long = Db.DataTypeEnum.adVarWChar
    Dim Cursor As Db.Recordset
    Dim Location As Db.CursorLocationEnum
    Dim FieldType As DataTypeEnum
    Dim State As Db.ObjectStateEnum

    Location = Db.adUseClientBatch
    FieldType = adInteger
    State = Db.ObjectStateEnum.adStateClosed
    Range("B2").Value2 = State
    Range("C2").Value2 = Db.RecordStatusEnum.adRecPermissionDenied Or adRecSchemaViolation
    Range("D2").Value2 = Location
    Range("E2").Value2 = FieldType
    Range("F2").Value2 = TextField
    Dim access As Db.ConnectModeEnum, level As IsolationLevelEnum
    access = Db.adModeReadWrite Or adModeShareDenyWrite
    level = Db.IsolationLevelEnum.adXactCursorStability
    Range("G2").Value2 = access
    Range("H2").Value2 = level
    Range("I2").Value2 = Db.ExecuteOptionEnum.adExecuteNoRecords Or adAsyncExecute
    Range("J2").Value2 = Db.PositionEnum.adPosEOF
    Range("K2").Value2 = Db.BookmarkEnum.adBookmarkLast
    Range("L2").Value2 = Db.SearchDirectionEnum.adSearchBackward
    Range("M2").Value2 = Db.FilterGroupEnum.adFilterConflictingRecords
    Range("N2").Value2 = Db.AffectEnum.adAffectAllChapters
    Range("O2").Value2 = Db.MarshalOptionsEnum.adMarshalModifiedOnly
    Dim buffer As Db.Stream, content As Db.StreamTypeEnum
    content = Db.adTypeText
    Range("P2").Value2 = content
    Range("Q2").Value2 = Db.StreamReadEnum.adReadLine
    Range("R2").Value2 = adWriteLine
    Range("S2").Value2 = Db.LineSeparatorsEnum.adLF
    Range("T2").Value2 = adSaveCreateOverWrite
    Range("U2").Value2 = Db.StreamOpenOptionsEnum.adOpenStreamUnspecified
End Sub
"#;
        #[cfg(windows)]
        const RECORDSET: &str = r#"
    Set buffer = New Db.Stream
    buffer.Type = content
    buffer.Open
    buffer.WriteText "first", adWriteLine
    buffer.WriteText "second"
    buffer.Position = 0
    Range("V2").Value2 = buffer.ReadText(adReadLine)
    Range("W2").Value2 = buffer.ReadText(adReadAll)
    buffer.Close
    On Error Resume Next
    buffer.Open "invalid:blocked"
    Range("X2").Value2 = Err.Number
    On Error GoTo 0
    Set Cursor = New Db.Recordset
    Cursor.CursorLocation = Location
    Cursor.Fields.Append "Quantity", FieldType
    Cursor.Fields.Append "Label", TextField, 40
    Cursor.Open
    Cursor.AddNew Array("Quantity", "Label"), Array(42, "In memory")
    Cursor.MoveFirst
    Range("A2").Value2 = Range("A1").CopyFromRecordset(Cursor)
    Cursor.Close
"#;
        #[cfg(windows)]
        let source = &SOURCE.replace("End Sub", &format!("{RECORDSET}End Sub"));
        #[cfg(not(windows))]
        let source = SOURCE;

        for (guid, version) in [
            ("{2A75196C-D9EB-4129-B803-931327F72D5C}", "2.8"),
            ("{B691E011-1797-432E-907A-4D8C69339129}", "6.1"),
        ] {
            let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
            let bytes = workbook.source.save_with_new_workbook_vba_project(
                &workbook.presentation,
                |book, sheets| {
                    let project = create_workbook_project(source, book, sheets)
                        .and_then(|project| edit_references(project, &super::Edit::AddRegistered {
                            name: "Db".into(),
                            libid: format!(r"*\G{guid}#{version}#0#C:\WorkbookProvided\db.tlb#ADO"),
                        }));
                    project.map_err(ibis_formats::Error::new)
                },
            ).unwrap();
            let workbook = open(bytes).unwrap();
            let mut events = super::super::saved_workbook_events(&workbook.source).unwrap();
            let mut document = Document::new(workbook.presentation);
            let sheet = document.presentation().slides[0].id;
            events.run_open(&mut document, sheet).unwrap();
            let sheet = ibis_doc_model::sheet_calc::worksheet_by_id(document.presentation(), sheet).unwrap();
            #[cfg(windows)]
            {
                assert_eq!(sheet.cell(0, 0).unwrap().value, CellValue::Number(42.0));
                assert_eq!(sheet.cell(0, 1).unwrap().value, CellValue::Text("In memory".into()));
                assert_eq!(sheet.cell(1, 0).unwrap().value, CellValue::Number(1.0));
            }
            assert_eq!(sheet.cell(1, 1).unwrap().value, CellValue::Number(0.0));
            assert_eq!(sheet.cell(1, 2).unwrap().value, CellValue::Number(196_608.0));
            assert_eq!(sheet.cell(1, 3).unwrap().value, CellValue::Number(3.0));
            assert_eq!(sheet.cell(1, 4).unwrap().value, CellValue::Number(3.0));
            assert_eq!(sheet.cell(1, 5).unwrap().value, CellValue::Number(202.0));
            #[cfg(windows)]
            {
                assert_eq!(sheet.cell(1, 21).unwrap().value, CellValue::Text("first".into()));
                assert_eq!(sheet.cell(1, 22).unwrap().value, CellValue::Text("second".into()));
                assert_eq!(sheet.cell(1, 23).unwrap().value, CellValue::Number(70.0));
            }
            for (column, expected) in (15..=20).zip([2., -2., 1., 10., 2., -1.]) {
                assert_eq!(sheet.cell(1, column).unwrap().value, CellValue::Number(expected));
            }
            for (column, expected) in (6..=14).zip([11., 4096., 144., -3., 2., -1., 5., 4., 1.]) {
                assert_eq!(sheet.cell(1, column).unwrap().value, CellValue::Number(expected));
            }
        }
    }

    #[test]
    fn vba_ado_enums_require_a_supported_identity_and_follow_reference_precedence() {
        use super::super::writer::create_workbook_project;

        let project = create_workbook_project("", "ThisWorkbook", &[]).unwrap();
        let mut directory = super::read_directory(&project).unwrap();
        let first = ReferenceDirectory::read(&directory).unwrap().entries.len();
        for (name, identity) in [
            ("UnknownVersion", "{2A75196C-D9EB-4129-B803-931327F72D5C}#2.7"),
            ("ModernDb", "{B691E011-1797-432E-907A-4D8C69339129}#6.1"),
        ] {
            super::apply(&mut directory, &super::Edit::AddRegistered {
                name: name.into(),
                libid: format!(r"*\G{identity}#0##ADO"),
            }).unwrap();
        }
        let parsed = ReferenceDirectory::read(&directory).unwrap();
        let catalog = super::portable_reference_enums(&parsed);
        assert!(!catalog.iter().any(|kind| kind.library == "UnknownVersion"));
        assert_eq!(catalog.iter().filter(|kind| kind.library == "ModernDb").count(), 26);
        let priority = |directory: &[u8], alias: &str| {
            let parsed = ReferenceDirectory::read(directory).unwrap();
            super::portable_reference_enums(&parsed).into_iter().find(|kind| {
                kind.library == alias && kind.name == "DataTypeEnum"
            }).unwrap().priority
        };
        assert_eq!(priority(&directory, "ModernDb"), first + 1);
        super::apply(&mut directory, &super::Edit::MoveUp(first + 1)).unwrap();
        assert_eq!(priority(&directory, "ModernDb"), first);
        super::apply(&mut directory, &super::Edit::Remove(first + 1)).unwrap();
        super::apply(&mut directory, &super::Edit::AddRegistered {
            name: "ClassicDb".into(),
            libid: r"*\G{2A75196C-D9EB-4129-B803-931327F72D5C}#2.8#0##ADO".into(),
        }).unwrap();
        assert!(priority(&directory, "ModernDb") < priority(&directory, "ClassicDb"));
        super::apply(&mut directory, &super::Edit::MoveUp(first + 1)).unwrap();
        assert!(priority(&directory, "ClassicDb") < priority(&directory, "ModernDb"));
    }

    #[test]
    fn vba_registered_library_path_can_point_to_an_embedded_resource() {
        let library = tempfile::NamedTempFile::new().unwrap();
        let exists = super::registered_type_library_file_exists;
        assert!(exists(library.path()));
        assert!(exists(&library.path().join("3")));
        for invalid in ["named", "+3", "65536"] {
            assert!(!exists(&library.path().join(invalid)));
        }
        assert!(!exists(&library.path().join("3").join("4")));
        let missing = tempfile::tempdir().unwrap().path().join("Missing.dll");
        assert!(!exists(&missing.join("3")));
    }

    #[test]
    fn rejects_truncated_directory_records() {
        for bytes in [vec![], vec![1, 0, 0xff, 0xff, 0xff, 0xff]] {
            assert!(ReferenceDirectory::read(&bytes).is_none());
        }
    }
}
