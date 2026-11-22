// SPDX-License-Identifier: AGPL-3.0-only

mod writer;

use std::io::{Cursor, Read, Seek, Write};
use std::path::{Component, Path};

use gpui_kit::component::input::{Editor, EditorState, InputState, Textarea, TextareaState};
use gpui_kit::component::v_flex;
use gpui_kit::*;

use crate::ext::*;
use crate::shell::chrome::{
    ActionButtonKind, ActionDefinition, Dropdown, DropdownItem, SidebarPanel, action_bar,
};
use crate::shell::dialog::SubmitType;
use crate::shell::editor::SlideEditor;
use crate::shell::i18n::{format, text};
use crate::vba_host::WorkbookMacro;

const MAX_PROJECT_BYTES: usize = 4 * 1024 * 1024;
const MAX_DIRECTORY_BYTES: usize = 1024 * 1024;
const MAX_MODULE_BYTES: usize = 128 * 1024;
const MAX_SOURCE_BYTES: usize = 1024 * 1024;
const MAX_MODULES: usize = 256;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum ModuleKind {
    Standard,
    Class,
    Document,
    Form,
    Unknown,
}

struct Module {
    name: String,
    kind: ModuleKind,
    source: String,
    draft: Option<String>,
    read_only: bool,
}

pub(crate) struct VbaInspector {
    modules: Vec<Module>,
    selected: usize,
    code: Entity<EditorState>,
    status: Option<SharedString>,
    procedure: Entity<InputState>,
    output: Entity<TextareaState>,
    workbook_module: Option<usize>,
    loaded: Option<(usize, WorkbookMacro)>,
}

#[ibis_office_macros::editor_ext(VbaInspectorExt)]
impl SlideEditor {
    pub(crate) fn open_vba_inspector(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        self.commit_cell_edit(cx);
        if self.wb().cell_edit.is_some() || self.panel_message.is_some() {
            return;
        }
        let inspected = self
            .source
            .as_ref()
            .map_or(Ok(None), |source| {
                source.workbook_vba_project(MAX_PROJECT_BYTES)
            })
            .map_err(|error| error.to_string())
            .and_then(|bytes| bytes.map(inspect_project).transpose());
        let (modules, status) = match inspected {
            Ok(Some(modules)) if !modules.is_empty() => (modules, None),
            Ok(_) => (Vec::new(), Some(text("xlsx.vba-inspect-empty"))),
            Err(error) => (
                Vec::new(),
                Some(format("xlsx.vba-inspect-error", &[("error", &error)]).into()),
            ),
        };
        let code = cx.new(|cx| {
            let mut state = EditorState::new(window, cx)
                .language("plaintext")
                .replaceable(false);
            if let Some(first) = modules.first() {
                state.set_value(first.source.as_str(), window, cx);
            }
            state
        });
        let workbook_module = self
            .source
            .as_ref()
            .and_then(|source| source.workbook_vba_code_name().ok())
            .map(|name| name.unwrap_or_else(|| "ThisWorkbook".into()))
            .and_then(|name| {
                modules.iter().position(|module| {
                    module.kind == ModuleKind::Document && module.name.eq_ignore_ascii_case(&name)
                })
            });
        let procedure = cx.new(|cx| {
            let mut input = InputState::new(window, cx);
            input.set_value("Main", window, cx);
            input
        });
        let output = cx.new(|cx| TextareaState::new(window, cx));
        let state = self.wb_mut();
        state.close_settings();
        state.panels.vba_inspector = Some(VbaInspector {
            modules,
            selected: 0,
            code,
            status,
            procedure,
            output,
            workbook_module,
            loaded: None,
        });
        self.sidebar_open = true;
        cx.notify();
    }

    fn save_vba_project_copy(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        if self.is_read_only() {
            return;
        }
        let Some(source) = self.source.clone() else {
            return;
        };
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        panel.store_draft(cx);
        let edits: Vec<_> = panel
            .modules
            .iter()
            .filter_map(|module| Some((module.name.clone(), module.draft.clone()?)))
            .collect();
        let presentation = self.presentation().clone();
        let directory = self
            .path
            .as_deref()
            .and_then(Path::parent)
            .unwrap_or(Path::new("."));
        let name = self
            .path
            .as_deref()
            .and_then(Path::file_stem)
            .and_then(|name| name.to_str())
            .unwrap_or("Workbook");
        let destination = cx.prompt_for_new_path(directory, Some(&format!("{name}-VBA.xlsm")));
        cx.spawn_in(window, async move |editor, cx| {
            let Ok(Ok(Some(path))) = destination.await else {
                return;
            };
            let saved = cx
                .background_executor()
                .spawn(async move { save_project_copy(&source, &presentation, &edits, &path) })
                .await;
            editor
                .update(cx, |editor, cx| {
                    editor.status = Some(match saved {
                        Ok(()) => text("xlsx.vba-project-copy-saved"),
                        Err(error) => format("xlsx.vba-inspect-error", &[("error", &error)]).into(),
                    });
                    cx.notify();
                })
                .ok();
        })
        .detach();
    }

    fn run_inspected_vba(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        if self.is_read_only() {
            return;
        }
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        let index = panel.selected;
        if panel
            .modules
            .get(index)
            .is_none_or(|module| module.kind != ModuleKind::Standard)
        {
            return;
        }
        panel.store_draft(cx);
        let name = panel.procedure.read(cx).value();
        let output = panel.output.clone();
        let runner = panel
            .loaded
            .take()
            .filter(|(prior, _)| *prior == index)
            .map(|(_, runner)| Ok(runner))
            .unwrap_or_else(|| compile_workbook_module(&panel.modules, index));
        let result = runner.and_then(|mut runner| {
            if !runner.has_procedure(name.trim()) {
                return Err(format!("VBA procedure {} was not found", name.trim()));
            }
            let mut events = self.wb_mut().panels.vba_events.take();
            let result = match &mut events {
                Some(events) => runner.invoke_event(
                    &mut self.document,
                    self.current_slide,
                    name.trim(),
                    None,
                    &mut events.enabled,
                    false,
                ),
                None => runner.invoke(&mut self.document, self.current_slide, name.trim(), &[]),
            };
            self.wb_mut().panels.vba_events = events;
            if let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() {
                panel.loaded = Some((index, runner));
            }
            result.map_err(|error| error.to_string())
        });
        let message = match result {
            Ok(result) => {
                self.sync_shape_formulas(cx);
                self.sync_peers(cx);
                if result.immediate_output.is_empty() {
                    text("xlsx.vba-ran").to_string()
                } else {
                    result.immediate_output.join("\n")
                }
            }
            Err(error) => error,
        };
        output.update(cx, |output, cx| output.set_value(message, window, cx));
        cx.notify();
    }

    fn toggle_workbook_vba_events(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        if self.wb_mut().panels.vba_events.take().is_some() {
            cx.notify();
            return;
        }
        if self.is_read_only() {
            return;
        }
        let Some(source) = self.source.clone() else {
            return;
        };
        let worksheet = self.current_slide;
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        panel.store_draft(cx);
        let output = panel.output.clone();
        let opening = panel
            .workbook_module
            .map(|index| compile_workbook_module(&panel.modules, index))
            .transpose();
        let events = source
            .worksheet_vba_code_names()
            .map_err(|error| error.to_string())
            .and_then(|names| load_sheet_events(&panel.modules, &names));
        let message = match (events, opening) {
            (Ok(mut events), Ok(opening)) => {
                let result = opening
                    .filter(|module| module.has_procedure("Workbook_Open"))
                    .map(|mut module| {
                        module.invoke_event(
                            &mut self.document,
                            worksheet,
                            "Workbook_Open",
                            None,
                            &mut events.enabled,
                            false,
                        )
                    })
                    .transpose();
                self.wb_mut().panels.vba_events = Some(events);
                self.sync_shape_formulas(cx);
                self.sync_peers(cx);
                match result {
                    Ok(Some(result)) if !result.immediate_output.is_empty() => {
                        result.immediate_output.join("\n")
                    }
                    Ok(_) => text("xlsx.vba-events-enabled").to_string(),
                    Err(error) => error.to_string(),
                }
            }
            (Err(error), _) | (_, Err(error)) => error,
        };
        output.update(cx, |output, cx| output.set_value(message, window, cx));
        cx.notify();
    }

    pub(crate) fn vba_sheet_events_active(&self) -> bool {
        self.sheet_state()
            .and_then(|state| state.panels.vba_events.as_ref())
            .is_some_and(|events| events.enabled && !events.sheets.is_empty())
    }

    pub(crate) fn dispatch_vba_sheet_changes(
        &mut self,
        targets: SheetChangeTargets,
        cx: &mut Context<Self>,
    ) {
        if !self.vba_sheet_events_active() {
            return;
        }
        let Some(mut events) = self.wb_mut().panels.vba_events.take() else {
            return;
        };
        for (worksheet, target) in targets {
            if let Err(error) = events.change(&mut self.document, worksheet, target) {
                self.status = Some(error.into());
                break;
            }
        }
        self.wb_mut().panels.vba_events = Some(events);
        self.sync_shape_formulas(cx);
    }

    pub(crate) fn vba_inspector_panel(&self, cx: &mut Context<Self>) -> Option<SidebarPanel> {
        let panel = self.wb().panels.vba_inspector.as_ref()?;
        let mut body = v_flex().gap_2();
        if let Some(status) = &panel.status {
            body = body.child(status.clone());
        } else {
            let items = panel
                .modules
                .iter()
                .enumerate()
                .map(|(index, module)| {
                    DropdownItem::new(module.name.clone()).on_select(std::rc::Rc::new(
                        move |this, window, cx| {
                            if let Some(panel) = this.wb_mut().panels.vba_inspector.as_mut() {
                                panel.store_draft(cx);
                                panel.selected = index;
                                let module = &panel.modules[index];
                                let source = module.draft.as_deref().unwrap_or(&module.source);
                                panel
                                    .code
                                    .update(cx, |input, cx| input.set_value(source, window, cx));
                            }
                            cx.notify();
                        },
                    ))
                })
                .collect();
            body = body
                .child(
                    Dropdown::new(
                        "vba-inspect-module",
                        panel.modules[panel.selected].name.clone(),
                        items,
                        &cx.entity().downgrade(),
                    )
                    .button_width(px(260.)),
                )
                .child(
                    Editor::new(&panel.code)
                        .h(px(300.))
                        .readonly(panel.modules[panel.selected].read_only || self.is_read_only())
                        .aria_label(text("xlsx.vba-inspect-source")),
                )
                .child(text("xlsx.vba-procedure"))
                .child(crate::shell::chrome::text_field(&panel.procedure).full_width())
                .child(
                    Textarea::new(&panel.output)
                        .readonly(true)
                        .h(px(80.))
                        .aria_label(text("xlsx.vba-output")),
                );
        }
        Some(
            SidebarPanel::with_footer(
                text("xlsx.vba-inspect"),
                body.into_any_element(),
                action_bar()
                    .action(
                        ActionDefinition::new(
                            "vba-run-workbook-procedure",
                            "",
                            ActionButtonKind::Normal,
                        )
                        .label(text("_xlsx.run"))
                        .no_submit()
                        .disabled(
                            self.is_read_only()
                                || panel
                                    .modules
                                    .get(panel.selected)
                                    .is_none_or(|module| module.kind != ModuleKind::Standard),
                        )
                        .on_click(
                            cx.listener(|this, _, window, cx| this.run_inspected_vba(window, cx)),
                        ),
                    )
                    .action(
                        ActionDefinition::new("vba-workbook-events", "", ActionButtonKind::Normal)
                            .label(text(if self.wb().panels.vba_events.is_some() {
                                "xlsx.vba-events-disable"
                            } else {
                                "xlsx.vba-events-enable"
                            }))
                            .no_submit()
                            .disabled(self.is_read_only() || panel.modules.is_empty())
                            .on_click(cx.listener(|this, _, window, cx| {
                                this.toggle_workbook_vba_events(window, cx)
                            })),
                    )
                    .action(
                        ActionDefinition::new(
                            "vba-save-project-copy",
                            "",
                            ActionButtonKind::Primary,
                        )
                        .label(text("xlsx.vba-save-project-copy"))
                        .no_submit()
                        .disabled(panel.modules.is_empty() || self.is_read_only())
                        .on_click(
                            cx.listener(|this, _, window, cx| {
                                this.save_vba_project_copy(window, cx)
                            }),
                        ),
                    ),
            )
            .modal_named("vba_inspector_panel")
            .submit_type(SubmitType::None),
        )
    }
}

impl VbaInspector {
    fn store_draft(&mut self, cx: &App) {
        if let Some(module) = self.modules.get_mut(self.selected) {
            let draft = self.code.read(cx).value();
            let replacement = (!module.source.lines().eq(draft.lines())).then(|| draft.to_string());
            if module.draft != replacement {
                module.draft = replacement;
                self.loaded = None;
            }
        }
    }
}

fn compile_workbook_module(modules: &[Module], index: usize) -> Result<WorkbookMacro, String> {
    fn source(module: &Module) -> &str {
        module
            .draft
            .as_deref()
            .unwrap_or(&module.source)
            .trim_end_matches('\0')
    }
    let classes: Vec<_> = modules
        .iter()
        .filter(|module| module.kind == ModuleKind::Class)
        .map(|module| {
            ibis_vba::parse_module(source(module))
                .map(|class| (module.name.as_str(), class))
                .map_err(|error| format!("{}: {error}", module.name))
        })
        .collect::<Result<_, _>>()?;
    WorkbookMacro::load_with_classes(source(&modules[index]), &classes)
        .map_err(|error| format!("{}: {error}", modules[index].name))
}

pub(crate) struct WorkbookEvents {
    enabled: bool,
    sheets: std::collections::BTreeMap<ibis_doc_model::SlideId, WorkbookMacro>,
}

impl WorkbookEvents {
    fn change(
        &mut self,
        document: &mut ibis_doc_model::Document,
        worksheet: ibis_doc_model::SlideId,
        target: Result<ibis_doc_model::CellRange, String>,
    ) -> Result<(), String> {
        if self.enabled
            && let Some(handler) = self.sheets.get_mut(&worksheet)
        {
            handler
                .invoke_event(
                    document,
                    worksheet,
                    "Worksheet_Change",
                    Some(target?),
                    &mut self.enabled,
                    true,
                )
                .map_err(|error| error.to_string())?;
        }
        Ok(())
    }
}

fn load_sheet_events(
    modules: &[Module],
    bindings: &[(ibis_doc_model::SlideId, String)],
) -> Result<WorkbookEvents, String> {
    let mut sheets = std::collections::BTreeMap::new();
    for (worksheet, name) in bindings {
        let Some(index) = modules.iter().position(|module| {
            module.kind == ModuleKind::Document && module.name.eq_ignore_ascii_case(name)
        }) else {
            continue;
        };
        let module = &modules[index];
        if !module
            .draft
            .as_deref()
            .unwrap_or(&module.source)
            .to_ascii_lowercase()
            .contains("worksheet_change")
        {
            continue;
        }
        let runtime = compile_workbook_module(modules, index)?;
        if runtime.has_procedure("Worksheet_Change") {
            sheets.insert(*worksheet, runtime);
        }
    }
    Ok(WorkbookEvents {
        enabled: true,
        sheets,
    })
}

type SheetChangeTargets = Vec<(
    ibis_doc_model::SlideId,
    Result<ibis_doc_model::CellRange, String>,
)>;

pub(crate) fn sheet_change_targets(commands: &[ibis_doc_model::Command]) -> SheetChangeTargets {
    use ibis_doc_model::{CellRange, Command, SheetCommand};
    let mut positions = std::collections::BTreeMap::<_, std::collections::BTreeSet<_>>::new();
    for command in commands {
        match command {
            Command::Sheet(SheetCommand::SetCells { sheet, edits }) => {
                positions
                    .entry(*sheet)
                    .or_default()
                    .extend(edits.iter().map(|edit| (edit.row, edit.column)));
            }
            Command::Sheet(SheetCommand::PasteCells { sheet, cells }) => {
                positions
                    .entry(*sheet)
                    .or_default()
                    .extend(cells.iter().map(|cell| (cell.row, cell.column)));
            }
            _ => {}
        }
    }
    positions
        .into_iter()
        .filter_map(|(sheet, cells)| {
            let &(first_row, initial_column) = cells.first()?;
            let &(last_row, _) = cells.last()?;
            let (first_column, last_column) = cells.iter().fold(
                (initial_column, initial_column),
                |(first, last), &(_, column)| (first.min(column), last.max(column)),
            );
            let area =
                u64::from(last_row - first_row + 1) * u64::from(last_column - first_column + 1);
            let target = if area == cells.len() as u64 {
                Ok(CellRange {
                    first_row,
                    first_column,
                    last_row,
                    last_column,
                })
            } else {
                Err("Worksheet_Change could not run for a non-contiguous selection".into())
            };
            Some((sheet, target))
        })
        .collect()
}

fn save_project_copy(
    source: &ibis_formats::Source,
    presentation: &ibis_doc_model::Presentation,
    edits: &[(String, String)],
    path: &Path,
) -> Result<(), String> {
    if !path
        .extension()
        .and_then(|extension| extension.to_str())
        .is_some_and(|extension| extension.eq_ignore_ascii_case("xlsm"))
    {
        return Err("The VBA workbook copy needs an .xlsm extension".into());
    }
    let mut project = source
        .workbook_vba_project(MAX_PROJECT_BYTES)
        .map_err(|error| error.to_string())?
        .ok_or("The workbook has no embedded VBA project")?;
    for (name, code) in edits {
        project = writer::replace_source(project, name, code)?;
    }
    let bytes = source
        .save_with_workbook_vba_project(presentation, project, Default::default())
        .map_err(|error| error.to_string())?;
    let directory = path.parent().ok_or("The save directory is unavailable")?;
    let mut temporary =
        tempfile::NamedTempFile::new_in(directory).map_err(|error| error.to_string())?;
    temporary
        .write_all(&bytes)
        .and_then(|()| temporary.as_file().sync_all())
        .map_err(|error| error.to_string())?;
    temporary
        .persist_noclobber(path)
        .map_err(|error| error.to_string())?;
    Ok(())
}

fn inspect_project(bytes: Vec<u8>) -> Result<Vec<Module>, String> {
    if bytes.len() > MAX_PROJECT_BYTES {
        return Err("VBA project exceeds the import size limit".into());
    }
    // Upstream ovba asserts on some malformed directories in debug builds.
    std::panic::catch_unwind(|| read_project(bytes))
        .map_err(|_| "Invalid or unsupported VBA project directory".to_string())?
}

fn read_project(bytes: Vec<u8>) -> Result<Vec<Module>, String> {
    let mut file = cfb::CompoundFile::open(Cursor::new(bytes.as_slice()))
        .map_err(|error| error.to_string())?;
    let metadata = read_stream(&mut file, "/PROJECT", MAX_DIRECTORY_BYTES)?;
    if !project_is_unlocked(&metadata) {
        return Err("The VBA project is protected or its protection state is invalid".into());
    }
    validate_compressed(
        &read_stream(&mut file, "/VBA/dir", MAX_DIRECTORY_BYTES)?,
        MAX_DIRECTORY_BYTES,
    )?;
    let project = ovba::open_project(bytes.clone()).map_err(|error| error.to_string())?;
    if project.modules.len() > MAX_MODULES {
        return Err("Too many modules in the VBA project".into());
    }
    let encoding = codepage::to_encoding(project.information.code_page)
        .ok_or("Unsupported VBA project metadata code page")?;
    let (metadata, invalid) = encoding.decode_without_bom_handling(&metadata);
    if invalid {
        return Err("Invalid VBA project metadata encoding".into());
    }
    let kinds = project_module_kinds(&metadata);
    let mut names = std::collections::HashSet::new();
    let mut modules = Vec::new();
    let mut size = 0usize;
    for module in &project.modules {
        if !names.insert(module.name.to_ascii_lowercase()) {
            return Err("Duplicate VBA module name".into());
        }
        let stream = Path::new(&module.stream_name);
        if module.stream_name.contains(['/', '\\'])
            || !matches!(stream.components().next(), Some(Component::Normal(_)))
        {
            return Err("Invalid VBA module stream name".into());
        }
        let stream = read_stream(&mut file, Path::new("/VBA").join(stream), MAX_PROJECT_BYTES)?;
        let compressed = stream
            .get(module.text_offset..)
            .ok_or("Invalid VBA module source offset")?;
        validate_compressed(compressed, MAX_MODULE_BYTES)?;
        let source = project
            .module_source(&module.name)
            .map_err(|error| error.to_string())?;
        size += source.len();
        if size > MAX_SOURCE_BYTES {
            return Err("VBA source exceeds the display limit".into());
        }
        modules.push(Module {
            name: module.name.clone(),
            kind: if matches!(module.module_type, ovba::ModuleType::Procedural) {
                ModuleKind::Standard
            } else {
                kinds
                    .get(&module.name.to_lowercase())
                    .copied()
                    .unwrap_or(ModuleKind::Unknown)
            },
            source,
            draft: None,
            read_only: module.read_only,
        });
    }
    Ok(modules)
}

fn project_module_kinds(metadata: &str) -> std::collections::BTreeMap<String, ModuleKind> {
    metadata
        .lines()
        .take_while(|line| !line.trim_start().starts_with('['))
        .filter_map(|line| {
            let (key, value) = line.split_once('=')?;
            let (kind, name) = match key {
                "Class" => (ModuleKind::Class, value),
                "Document" => (ModuleKind::Document, value.split_once('/')?.0),
                "BaseClass" => (ModuleKind::Form, value),
                _ => return None,
            };
            Some((name.to_lowercase(), kind))
        })
        .collect()
}

fn read_stream<R: Read + Seek>(
    file: &mut cfb::CompoundFile<R>,
    path: impl AsRef<Path>,
    limit: usize,
) -> Result<Vec<u8>, String> {
    let mut result = Vec::new();
    file.open_stream(path)
        .map_err(|error| error.to_string())?
        .take(limit as u64 + 1)
        .read_to_end(&mut result)
        .map_err(|error| error.to_string())?;
    if result.len() > limit {
        return Err("VBA stream exceeds the import size limit".into());
    }
    Ok(result)
}

/// MS-OVBA 2.3.1.15 and 2.4.3.3. Only inspect protection flags.
fn project_is_unlocked(project: &[u8]) -> bool {
    let Some(encrypted) = project.split(|&byte| byte == b'\n').find_map(|line| {
        let line = line.strip_suffix(b"\r").unwrap_or(line);
        line.strip_prefix(b"CMG=\"")?.strip_suffix(b"\"")
    }) else {
        return false;
    };
    if !(22..=28).contains(&encrypted.len()) || encrypted.len() % 2 != 0 {
        return false;
    }
    let Some(bytes) = encrypted
        .as_chunks::<2>()
        .0
        .iter()
        .map(|digits| {
            let digits = std::str::from_utf8(digits).ok()?;
            u8::from_str_radix(digits, 16).ok()
        })
        .collect::<Option<Vec<_>>>()
    else {
        return false;
    };
    let [seed, version, key, body @ ..] = bytes.as_slice() else {
        return false;
    };
    if seed ^ version != 2 {
        return false;
    }
    let mut previous = *key;
    let mut earlier = *version;
    let mut plain = seed ^ key;
    let plain: Vec<_> = body
        .iter()
        .map(|&byte| {
            plain = byte ^ earlier.wrapping_add(plain);
            earlier = previous;
            previous = byte;
            plain
        })
        .collect();
    let ignored = usize::from((seed & 6) / 2);
    matches!(plain.get(ignored..), Some([4, 0, 0, 0, flags, _, _, _]) if flags & 7 == 0)
}

/// Check MS-OVBA copy tokens and output length before handing a compressed
/// container to the project decoder. Offsets are relative to a 4 KiB chunk.
fn validate_compressed(data: &[u8], maximum: usize) -> Result<(), String> {
    let invalid = || "Invalid VBA compressed stream".to_string();
    let Some(mut data) = data.strip_prefix(&[1]) else {
        return Err(invalid());
    };
    let mut total = 0;
    while !data.is_empty() {
        let header = u16::from_le_bytes(data.first_chunk().copied().ok_or_else(invalid)?);
        let len = (header & 0x0fff) as usize + 3;
        if (header >> 12) & 7 != 3 {
            return Err(invalid());
        }
        let (chunk, rest) = data.split_at_checked(len).ok_or_else(invalid)?;
        let size = if header & 0x8000 != 0 {
            compressed_size(&chunk[2..]).ok_or_else(invalid)?
        } else if len == 4098 {
            4096
        } else {
            return Err(invalid());
        };
        total += size;
        if total > maximum {
            return Err("VBA decompressed stream exceeds the import size limit".into());
        }
        data = rest;
    }
    Ok(())
}

fn compressed_size(mut tokens: &[u8]) -> Option<usize> {
    let mut size = 0usize;
    while let Some((&flags, rest)) = tokens.split_first() {
        tokens = rest;
        for bit in 0..8 {
            if tokens.is_empty() {
                break;
            }
            if flags & (1 << bit) == 0 {
                tokens = &tokens[1..];
                size += 1;
            } else {
                let offset_bits = (usize::BITS - size.saturating_sub(1).leading_zeros()).max(4);
                let length_bits = 16 - offset_bits;
                let token = u16::from_le_bytes(*tokens.first_chunk()?);
                let offset = usize::from(token >> length_bits) + 1;
                if offset > size {
                    return None;
                }
                size += usize::from(token & ((1 << length_bits) - 1)) + 3;
                tokens = &tokens[2..];
            }
            if size > 4096 {
                return None;
            }
        }
    }
    Some(size)
}

#[cfg(test)]
mod tests {
    use super::{MAX_PROJECT_BYTES, inspect_project, validate_compressed};
    use std::io::{Cursor, Write};

    fn write_stream(file: &mut cfb::CompoundFile<Cursor<Vec<u8>>>, path: &str, data: &[u8]) {
        file.create_stream(path).unwrap().write_all(data).unwrap();
    }

    fn compressed_literals(data: &[u8]) -> Vec<u8> {
        let mut output = vec![1, 0, 0];
        for group in data.chunks(8) {
            output.push(0);
            output.extend(group);
        }
        let header = 0xb000 | (output.len() - 4) as u16;
        output[1..3].copy_from_slice(&header.to_le_bytes());
        output
    }

    fn fixture(protection: &[u8], source_offset: u32) -> Vec<u8> {
        fn record(directory: &mut Vec<u8>, id: u16, value: &[u8]) {
            directory.extend(id.to_le_bytes());
            directory.extend((value.len() as u32).to_le_bytes());
            directory.extend(value);
        }
        let mut dir = Vec::new();
        for (id, value) in [(0x01, 3u32), (0x02, 0x411), (0x14, 0x411)] {
            record(&mut dir, id, &value.to_le_bytes());
        }
        record(&mut dir, 0x03, &932u16.to_le_bytes());
        record(&mut dir, 0x04, b"VBAProject");
        for id in [0x05, 0x40, 0x06, 0x3d] {
            record(&mut dir, id, &[]);
        }
        for id in [0x07, 0x08, 0x09] {
            record(&mut dir, id, &0u32.to_le_bytes());
        }
        dir.extend([0; 2]); // PROJECTVERSION minor version.
        record(&mut dir, 0x0f, &1u16.to_le_bytes());
        record(&mut dir, 0x13, &0xffffu16.to_le_bytes());
        record(&mut dir, 0x19, b"Module1");
        record(&mut dir, 0x1a, b"Module1");
        record(&mut dir, 0x32, b"M\0o\0d\0u\0l\0e\x001\0");
        record(&mut dir, 0x1c, &[]);
        record(&mut dir, 0x48, &[]);
        record(&mut dir, 0x31, &source_offset.to_le_bytes());
        record(&mut dir, 0x1e, &0u32.to_le_bytes());
        record(&mut dir, 0x2c, &0xffffu16.to_le_bytes());
        record(&mut dir, 0x21, &[]);
        record(&mut dir, 0x2b, &[]);
        record(&mut dir, 0x10, &[]);
        let mut file = cfb::CompoundFile::create(Cursor::new(Vec::new())).unwrap();
        file.create_storage("/VBA").unwrap();
        write_stream(&mut file, "/PROJECT", protection);
        write_stream(&mut file, "/VBA/dir", &compressed_literals(&dir));
        write_stream(
            &mut file,
            "/VBA/Module1",
            &compressed_literals(b"Option Explicit\r\n' \x93\xfa\x96\x7b\x8c\xea\r\n"),
        );
        file.into_inner().into_inner()
    }

    const UNLOCKED: &[u8] = b"CMG=\"0705D8E3D8EDDBF1DBF1DBF1DBF1\"\r\n";

    #[test]
    fn inspects_decoded_module_source_with_registry_ovba() {
        let modules = inspect_project(fixture(UNLOCKED, 0)).unwrap();
        assert_eq!(modules.len(), 1);
        assert_eq!(modules[0].name, "Module1");
        assert_eq!(modules[0].source, "Option Explicit\r\n' 日本語\r\n");
    }

    #[test]
    fn rejects_unknown_protection_and_invalid_source_offsets() {
        assert!(
            inspect_project(fixture(b"CMG=\"0000\"\r\n", 0))
                .err()
                .unwrap()
                .contains("protected")
        );
        assert!(
            inspect_project(fixture(UNLOCKED, 1024))
                .err()
                .unwrap()
                .contains("offset")
        );
    }

    #[test]
    fn edits_sources_in_the_workbook_code_page_and_preserves_unrelated_streams() {
        let original = fixture(UNLOCKED, 0);
        let mut file = cfb::CompoundFile::open(Cursor::new(original)).unwrap();
        file.create_storage("/UserForm1").unwrap();
        write_stream(&mut file, "/UserForm1/f", b"opaque form design");
        write_stream(&mut file, "/UserForm1/o", b"opaque control properties");
        write_stream(&mut file, "/VBA/__SRP_0", b"stale performance cache");
        let original = file.into_inner().into_inner();
        let source = "Option Explicit\nSub Main()\nDebug.Print \"日本語\"\nEnd Sub\n";
        let changed = super::writer::replace_source(original.clone(), "Module1", source).unwrap();
        let modules = inspect_project(changed.clone()).unwrap();
        assert_eq!(modules[0].source, source.replace('\n', "\r\n"));
        let mut file = cfb::CompoundFile::open(Cursor::new(changed)).unwrap();
        assert!(!file.exists("/VBA/__SRP_0"));
        assert_eq!(
            super::read_stream(&mut file, "/UserForm1/f", 100).unwrap(),
            b"opaque form design"
        );
        assert_eq!(
            super::read_stream(&mut file, "/UserForm1/o", 100).unwrap(),
            b"opaque control properties"
        );
        assert!(super::writer::replace_source(original.clone(), "Module1", "Rem 🚀").is_err());
        assert!(
            super::writer::replace_source(original, "Module1", "Attribute VB_Name = \"Different\"")
                .is_err()
        );
    }

    #[test]
    fn workbook_module_runs_with_class_and_an_explicit_open_entry() {
        let kinds = super::project_module_kinds(
            "Document=ThisWorkbook/&H00000000\r\nClass=Counter\r\nBaseClass=UserForm1\r\n",
        );
        assert_eq!(kinds["userform1"], super::ModuleKind::Form);
        let module = |name: &str, source: &str| super::Module {
            name: name.into(),
            kind: kinds[&name.to_lowercase()],
            source: source.into(),
            draft: None,
            read_only: false,
        };
        let modules = [
            module(
                "ThisWorkbook",
                r#"
Attribute VB_Name = "ThisWorkbook"
Attribute VB_PredeclaredId = True
Private Sub Workbook_Open()
    Dim item As Counter
    Set item = New Counter
    Range("A1") = item.Amount
End Sub
"#,
            ),
            module(
                "Counter",
                r#"
Attribute VB_Name = "Counter"
Attribute VB_Exposed = False
Public Amount As Long
Private Sub Class_Initialize()
    Me.Amount = 42
End Sub
"#,
            ),
        ];
        let mut document =
            ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let mut open_handler = super::compile_workbook_module(&modules, 0).unwrap();
        assert!(open_handler.has_procedure("Workbook_Open"));
        assert_eq!(document.undo_len(), 0);
        open_handler
            .invoke(&mut document, worksheet, "Workbook_Open", &[])
            .unwrap();
        let sheet = ibis_doc_model::sheet_calc::sheet_of_slide(
            document.presentation().slide(worksheet).unwrap(),
        )
        .unwrap();
        assert_eq!(
            sheet.cell(0, 0).unwrap().value,
            ibis_doc_model::CellValue::Number(42.0)
        );
        assert!(document.undo());
    }

    #[test]
    fn worksheet_change_receives_a_range_and_retains_undo_and_event_suppression() {
        use ibis_doc_model::{CellEdit, CellInput, CellValue, Command, Document, SheetCommand};
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let id = document.presentation().slides[0].id;
        let module = super::Module {
            name: "Sheet1".into(),
            kind: super::ModuleKind::Document,
            source: r#"
Private Sub Worksheet_Change(ByVal Target As Range)
    Range("D1") = Target.Address
    Application.EnableEvents = False
End Sub
"#
            .into(),
            read_only: false,
            draft: None,
        };
        let mut events = super::load_sheet_events(&[module], &[(id, "Sheet1".into())]).unwrap();
        let edit = |row, column| CellEdit {
            row,
            column,
            input: CellInput::Value(CellValue::Number(5.0)),
        };
        let commands = vec![Command::Sheet(SheetCommand::SetCells {
            sheet: id,
            edits: vec![edit(0, 0), edit(0, 1)],
        })];
        let targets = super::sheet_change_targets(&commands);
        document.execute(commands).unwrap();
        for (sheet, target) in targets {
            events.change(&mut document, sheet, target).unwrap();
        }
        assert!(!events.enabled);
        let sheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(document.presentation().slide(id).unwrap())
                .unwrap();
        assert_eq!(
            sheet.cell(0, 3).unwrap().value,
            CellValue::Text("$A$1:$B$1".into())
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        let commands = vec![Command::Sheet(SheetCommand::SetCells {
            sheet: id,
            edits: vec![edit(1, 0)],
        })];
        let targets = super::sheet_change_targets(&commands);
        document.execute(commands).unwrap();
        for (sheet, target) in targets {
            events.change(&mut document, sheet, target).unwrap();
        }
        let sheet =
            ibis_doc_model::sheet_calc::sheet_of_slide(document.presentation().slide(id).unwrap())
                .unwrap();
        assert!(sheet.cell(0, 3).is_none());
    }

    #[test]
    fn bounds_compressed_input_before_decoding() {
        let data = compressed_literals(b"abc");
        assert!(validate_compressed(&data, 3).is_ok());
        assert!(validate_compressed(&data, 2).is_err());
        assert!(validate_compressed(&data[..data.len() - 1], 3).is_err());
        assert!(validate_compressed(&[1, 2, 0xb0, 1, 0, 0], 4096).is_err());
    }

    #[test]
    #[ignore = "requires IBIS_VBA_INSPECT_FIXTURE pointing to an unlocked XLSM with a macro"]
    fn reads_embedded_project_from_xlsm() {
        let path = std::env::var_os("IBIS_VBA_INSPECT_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        assert!(workbook.source.workbook_vba_project(1).is_err());
        let project = workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(project).unwrap();
        assert!(modules.iter().any(|module| {
            !module.name.is_empty()
                && module
                    .source
                    .lines()
                    .any(|line| line.trim().eq_ignore_ascii_case("End Sub"))
        }));
        let module = modules.iter().find(|module| !module.read_only).unwrap();
        let edited = format!(
            "{}\r\n' round-trip VBA source probe\r\n",
            module.source.trim_end_matches('\0')
        );
        let directory = tempfile::tempdir().unwrap();
        let path = directory.path().join("RoundTrip.xlsm");
        let edits = [(module.name.clone(), edited)];
        super::save_project_copy(&workbook.source, &workbook.presentation, &edits, &path).unwrap();
        assert!(
            super::save_project_copy(&workbook.source, &workbook.presentation, &edits, &path)
                .is_err()
        );
        let saved = ibis_formats::open(std::fs::read(&path).unwrap()).unwrap();
        let after = inspect_project(
            saved
                .source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap(),
        )
        .unwrap();
        assert!(after.iter().any(|candidate| candidate.name == module.name
            && candidate.source.contains("round-trip VBA source probe")));
    }
}
