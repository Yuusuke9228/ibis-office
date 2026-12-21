// SPDX-License-Identifier: AGPL-3.0-only

//! The built-in VBA engine's worksheet host.

use ibis_calc::formula::parser::{MAX_COLUMN, MAX_ROW, column_index, parse_cell};
use ibis_doc_model::sheet_command::Axis;
use ibis_doc_model::{
    CalcMode, CellAlign, CellEdit, CellError, CellInput, CellRange, CellStyle, CellValue, Command,
    Document, EMU_PER_POINT, ShapeId, Sheet, SheetCell, SheetCommand, SlideId, StyleChange,
};
use ibis_vba::{
    AutomationClass, Evaluation, Host, HostError, HostEvent, Module, ObjectHandle,
    ProjectConstants, RuntimeError, Session, SourceError, Value, VbaArray,
    parse_module_with_bindings,
};
use std::{
    cell::RefCell,
    collections::{BTreeMap, BTreeSet, VecDeque},
    fmt,
    rc::Rc,
    sync::{
        Arc,
        atomic::{AtomicU64, Ordering},
    },
};

#[path = "vba_host/list_box.rs"]
mod list_box;
pub(crate) use list_box::{ListBox, ListSelectionGesture};
pub(crate) use list_box::MatchEntry;
#[path = "vba_host/defined_names.rs"]
mod defined_names;
#[path = "vba_host/legacy_arrays.rs"]
mod legacy_arrays;
#[path = "vba_host/document_properties.rs"]
mod document_properties;
use defined_names::NameKey;
#[path = "vba_host/charts.rs"]
mod charts;
#[path = "vba_host/evaluate.rs"]
mod evaluate;
#[path = "vba_host/form_controls.rs"]
mod form_controls;
pub(crate) use form_controls::validate_control_name;
#[path = "vba_host/range_differences.rs"]
mod range_differences;
#[path = "vba_host/range_query.rs"]
mod range_query;
#[path = "vba_host/range_autofit.rs"]
mod range_autofit;
#[path = "vba_host/range_goal_seek.rs"]
mod range_goal_seek;
#[path = "vba_host/range_text_columns.rs"]
mod range_text_columns;
#[path = "vba_host/range_format.rs"]
mod range_format;
mod format_conditions;
#[path = "vba_host/pivot_tables.rs"]
mod pivot_tables;
#[path = "vba_host/shapes.rs"]
mod shapes;
use format_conditions::ConditionObject;
use range_format::{
    RangeFormat, RangeStyleProperty, XL_COLOR_INDEX_NONE, XL_THEME_COLORS, XL_UNDERLINES,
};
#[path = "vba_host/borders.rs"]
mod borders;
use borders::Borders;
#[path = "vba_host/auto_filter.rs"]
pub(crate) mod auto_filter;
#[path = "vba_host/axis_visibility.rs"]
pub(crate) mod axis_visibility;
#[path = "vba_host/find_format.rs"]
mod find_format;
#[path = "vba_host/list_objects.rs"]
pub(crate) mod list_objects;
#[path = "vba_host/outline.rs"]
mod outline;
#[path = "vba_host/page_setup.rs"]
mod page_setup;
pub(crate) use page_setup::PAPER_SIZE_ENUM;
#[path = "vba_host/protection.rs"]
mod protection;
#[path = "vba_host/range_autofill.rs"]
mod range_autofill;
#[path = "vba_host/external_copy.rs"]
mod external_copy;
#[path = "vba_host/range_clipboard.rs"]
pub(crate) mod range_clipboard;
#[path = "vba_host/range_delete.rs"]
pub(crate) mod range_delete;
#[path = "vba_host/range_subtotal.rs"]
mod range_subtotal;
#[path = "vba_host/range_consolidate.rs"]
mod range_consolidate;
#[path = "vba_host/range_dependencies.rs"]
mod range_dependencies;
#[path = "vba_host/range_hyperlinks.rs"]
mod range_hyperlinks;
#[path = "vba_host/range_insert.rs"]
mod range_insert;
#[path = "vba_host/range_notes.rs"]
mod range_notes;
#[path = "vba_host/threaded_comments.rs"]
mod threaded_comments;
#[path = "vba_host/range_remove_duplicates.rs"]
pub(crate) mod range_remove_duplicates;
#[path = "vba_host/range_replace.rs"]
mod range_replace;
#[path = "vba_host/range_sort.rs"]
mod range_sort;
#[path = "vba_host/sort_objects.rs"]
mod sort_objects;
#[path = "vba_host/tab_strip.rs"]
mod tab_strip;
pub(crate) use tab_strip::{TRANSITION_EFFECTS, form_tab_accelerator};
#[path = "vba_host/validation.rs"]
mod validation;
pub(crate) use validation::validation_source;
#[cfg(not(target_family = "wasm"))]
#[path = "vba_host/workbook_input.rs"]
mod workbook_input;
#[path = "vba_host/open_workbooks.rs"]
mod open_workbooks;
#[path = "vba_host/workbook_links.rs"]
mod workbook_links;
#[cfg(not(target_family = "wasm"))]
#[path = "vba_host/fixed_format.rs"]
mod fixed_format;
#[cfg(not(target_family = "wasm"))]
mod program_settings;
#[cfg(windows)]
mod recordset;
#[path = "vba_host/formula_local.rs"]
mod formula_local;
#[path = "vba_host/international.rs"]
pub(crate) mod international;
#[path = "vba_host/number_format_local.rs"]
mod number_format_local;
#[path = "vba_host/file_system_object.rs"]
mod file_system_object;
#[path = "vba_host/webservice.rs"]
mod webservice;
#[path = "vba_host/worksheet_function_catalog.rs"]
pub(crate) mod worksheet_function_catalog;
#[path = "vba_host/worksheet_functions.rs"]
mod worksheet_functions;

pub(crate) fn worksheet_function_vartype(name: &str) -> Option<i16> {
    worksheet_functions::signature(name)?.1
}

mod convert_formula;
#[cfg(windows)]
mod native_declare;
pub(crate) mod addins;

#[path = "vba_host/worksheet_tab.rs"]
mod worksheet_tab;

const FORM_OBJECT: ObjectHandle = ObjectHandle(u64::MAX - 1);
const CONTROLS_HANDLE_MASK: u64 = 1 << 61;
const CONTROL_HANDLE_MASK: u64 = 1 << 62;
const WORKSHEET_HANDLE_MASK: u64 = 1 << 63;
const APPLICATION_OBJECT: ObjectHandle = ObjectHandle(u64::MAX);
const WORKBOOK_OBJECT: ObjectHandle = ObjectHandle(u64::MAX - 2);
const WORKSHEETS_OBJECT: ObjectHandle = ObjectHandle(u64::MAX - 3);
const WINDOW_OBJECT: ObjectHandle = ObjectHandle(u64::MAX - 12);
const WINDOWS_OBJECT: ObjectHandle = ObjectHandle(u64::MAX - 13);
const WORKBOOKS_OBJECT: ObjectHandle = ObjectHandle(u64::MAX - 14);
const SHEETS_OBJECT: ObjectHandle = ObjectHandle(u64::MAX - 15);
#[path = "vba_host/window.rs"]
mod workbook_window;
const WORKBOOK_NAMES: ObjectHandle = ObjectHandle(u64::MAX - 4);
const WORKSHEET_FUNCTION_OBJECT: ObjectHandle = ObjectHandle(u64::MAX - 5);
const RETURN_INTEGER_BASE: u64 = 1 << 51;
static NEXT_RETURN_INTEGER: AtomicU64 = AtomicU64::new(RETURN_INTEGER_BASE);
const MAX_RANGE_AREAS: usize = 4096;
const MAX_RANGE_OBJECTS: usize = 65_536;
pub(crate) const MAX_RANGE_INSPECT_CELLS: u64 = 65_536;
const MAX_SPARSE_RANGE_INSPECT_CELLS: usize = 1_000_000;
const MAX_RANGE_COMBINATION_CHECKS: usize = 262_144;
const MAX_FIND_PATTERN_WORK: usize = 32 * 1024 * 1024;
const XL_DOWN: i64 = -4121;
const XL_CREATOR_CODE: i32 = i32::from_be_bytes(*b"XCEL");
const XL_UP: i64 = -4162;
const XL_TO_LEFT: i64 = -4159;
const XL_TO_RIGHT: i64 = -4161;
const FIND_PARAMETERS: &[&str] = &[
    "what",
    "after",
    "lookin",
    "lookat",
    "searchorder",
    "searchdirection",
    "matchcase",
    "matchbyte",
    "searchformat",
];
const RANGE_COMBINATION_PARAMETERS: [&str; 30] = [
    "arg1", "arg2", "arg3", "arg4", "arg5", "arg6", "arg7", "arg8", "arg9", "arg10", "arg11",
    "arg12", "arg13", "arg14", "arg15", "arg16", "arg17", "arg18", "arg19", "arg20", "arg21",
    "arg22", "arg23", "arg24", "arg25", "arg26", "arg27", "arg28", "arg29", "arg30",
];
pub(super) const MAX_CELL_WRITES: usize = 4096;
const MAX_CELL_TEXT_BYTES: usize = 8 * 1024 * 1024;
const XL_CALC_AUTOMATIC: i32 = -4105;
const XL_CALC_MANUAL: i32 = -4135;
const XL_CALC_SEMIAUTOMATIC: i32 = 2;
pub(crate) const CELL_ERRORS: [(&str, u16, CellError); 8] = [
    ("xlerrnull", 2000, CellError::Null),
    ("xlerrdiv0", 2007, CellError::Div0),
    ("xlerrvalue", 2015, CellError::Value),
    ("xlerrref", 2023, CellError::Ref),
    ("xlerrname", 2029, CellError::Name),
    ("xlerrnum", 2036, CellError::Num),
    ("xlerrna", 2042, CellError::NA),
    ("xlerrspill", 2045, CellError::Spill),
];

#[path = "vba_host/application_environment.rs"]
mod application_environment;
#[path = "vba_host/workbook_save.rs"]
pub(crate) mod workbook_save;
#[path = "vba_host/file_dialog.rs"]
pub(crate) mod file_dialog;
#[path = "vba_host/print_out.rs"]
pub(crate) mod print_out;
#[path = "vba_host/on_key.rs"]
pub(crate) mod on_key;
#[path = "vba_host/cell_characters.rs"]
mod cell_characters;
#[cfg(test)]
#[path = "vba_host/everyday_macro_tests.rs"]
mod everyday_macro_tests;
#[path = "vba_host/application_input.rs"]
mod application_input;

#[derive(Debug)]
pub enum WorkbookMacroError {
    Source(SourceError),
    Runtime(RuntimeError),
    WorksheetUnavailable,
    Commit(String),
}

impl fmt::Display for WorkbookMacroError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::Source(error) => error.fmt(f),
            Self::Runtime(error) => error.fmt(f),
            Self::WorksheetUnavailable => f.write_str("The macro requires an active worksheet"),
            Self::Commit(error) => f.write_str(error),
        }
    }
}

impl std::error::Error for WorkbookMacroError {}

/// Run caller-authorized source against the selected worksheet. Workbook edits
/// become visible together and use one undo step when the procedure succeeds.
pub fn run_workbook_macro(
    document: &mut Document,
    worksheet: SlideId,
    source: &str,
    name: &str,
    arguments: &[Value],
) -> Result<Evaluation, WorkbookMacroError> {
    WorkbookMacro::load(source)?.invoke(document, worksheet, name, arguments)
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum ControlKind {
    Frame,
    Label,
    Image,
    Button(CommandKeys),
    TextBox,
    RefEdit,
    ListBox,
    ComboBox { editable: bool },
    TabStrip,
    MultiPage,
    Page,
    CheckBox,
    OptionButton,
    ToggleButton,
    Numeric(NumericControl),
}

#[derive(Clone, Copy, Default, PartialEq, Eq)]
pub(crate) struct CommandKeys {
    pub default: bool,
    pub cancel: bool,
    pub keep_focus_on_click: bool,
}

impl ControlKind {
    pub(crate) fn has_caption_accelerator(self) -> bool {
        self.toggles() || matches!(self, Self::Label | Self::Button(_))
    }

    fn class_name(self) -> &'static str {
        match self {
                    ControlKind::Label => "Label",
                    ControlKind::Image => "Image",
                    ControlKind::Frame => "Frame",
                    ControlKind::Button(_) => "CommandButton",
                    ControlKind::TextBox => "TextBox",
                    ControlKind::RefEdit => "RefEdit",
                    ControlKind::ListBox => "ListBox",
                    ControlKind::ComboBox { .. } => "ComboBox",
                    ControlKind::CheckBox => "CheckBox",
                    ControlKind::OptionButton => "OptionButton",
                    ControlKind::ToggleButton => "ToggleButton",
                    ControlKind::TabStrip => "TabStrip",
                    ControlKind::MultiPage => "MultiPage",
                    ControlKind::Page => "Page",
                    ControlKind::Numeric(settings) if settings.large_change.is_some() => {
                        "ScrollBar"
                    }
                    ControlKind::Numeric(_) => "SpinButton",
                        }
    }

    pub(crate) fn has_text_settings(self) -> bool {
        self.has_text_value() || matches!(self, Self::ComboBox { .. })
    }

    fn supports_locked(self) -> bool {
        self.has_text_settings() || self.toggles() || self == Self::ListBox
    }

    pub(crate) fn has_text_value(self) -> bool {
        matches!(self, Self::TextBox | Self::RefEdit)
    }

    pub(crate) fn supports_text_key_press(self) -> bool {
        matches!(self, Self::TextBox | Self::ComboBox { editable: true })
    }

    pub(crate) fn accepts_control_source(self) -> bool {
        self.has_text_value() || matches!(self, Self::CheckBox | Self::ToggleButton | Self::Numeric(_))
    }

    pub(crate) fn can_take_focus(self) -> bool {
        !matches!(self, Self::Page | Self::Label | Self::Image)
    }

    pub fn toggles(self) -> bool {
        matches!(
            self,
            Self::CheckBox | Self::OptionButton | Self::ToggleButton
        )
    }

    fn exposes_caption(self) -> bool {
        !matches!(
            self,
            Self::TextBox
                | Self::Image
                | Self::ListBox
                | Self::ComboBox { .. }
                | Self::TabStrip
                | Self::MultiPage
                | Self::Numeric(_)
        )
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) struct NumericControl {
    pub min: i32,
    pub max: i32,
    pub small_change: i32,
    pub large_change: Option<i32>,
    pub orientation: i32,
    pub delay: i32,
}

impl NumericControl {
    pub(crate) fn msforms_defaults(scrollbar: bool) -> Self {
        Self {
            min: 0,
            max: if scrollbar { 32_767 } else { 100 },
            small_change: 1,
            large_change: scrollbar.then_some(1),
            orientation: -1,
            delay: 50,
        }
    }

    pub fn bounds(self) -> std::ops::RangeInclusive<i32> {
        self.min.min(self.max)..=self.min.max(self.max)
    }

    pub fn offset(self, current: i32, amount: i32, forward: bool) -> i32 {
        let amount = i64::from(amount);
        let positive = forward == (self.min <= self.max);
        let result = i64::from(current) + if positive { amount } else { -amount };
        let bounds = self.bounds();
        result.clamp(i64::from(*bounds.start()), i64::from(*bounds.end())) as i32
    }

    pub fn fraction(self, current: i32) -> f32 {
        if self.min == self.max {
            return 0.;
        }
        ((f64::from(current) - f64::from(self.min)) / (f64::from(self.max) - f64::from(self.min)))
            as f32
    }

    pub fn position(self, fraction: f32) -> i32 {
        let offset =
            f64::from(fraction.clamp(0., 1.)) * (f64::from(self.max) - f64::from(self.min));
        (f64::from(self.min) + offset).round_ties_even() as i32
    }
}

#[derive(Clone, Copy, Default, Debug, PartialEq, Eq)]
pub(crate) enum FormTextAlign {
    #[default]
    Left = 1,
    Center = 2,
    Right = 3,
}

impl FormTextAlign {
    fn from_vba(value: &Value) -> Result<Self, HostError> {
        match range_geometry_argument(Some(value))? {
            Some(1) => Ok(Self::Left),
            Some(2) => Ok(Self::Center),
            Some(3) => Ok(Self::Right),
            _ => Err(HostError::new(380, "Invalid TextAlign property value")),
        }
    }

    fn for_control(kind: ControlKind) -> bool {
        matches!(kind, ControlKind::Label | ControlKind::TextBox | ControlKind::ComboBox { .. })
    }

    pub(crate) fn rendered(self) -> gpui_kit::TextAlign {
        match self {
            Self::Left => gpui_kit::TextAlign::Left,
            Self::Center => gpui_kit::TextAlign::Center,
            Self::Right => gpui_kit::TextAlign::Right,
        }
    }
}

#[derive(Clone, Default)]
pub(crate) struct TextEditing {
    pub caption_picture: Option<Box<FormPicture>>,
    pub picture_position: Option<u8>,
    pub caption_wrap: Option<bool>,
    pub accelerator: u16,
    pub text_align: FormTextAlign,
    pub(crate) font: Option<form_fonts::FormFont>,
    pub multiline: bool,
    pub password_char: u16,
    pub enter_key_behavior: bool,
    pub recall_selection: bool,
    pub tab_key_behavior: bool,
    pub auto_tab: bool,
    pub locked: bool,
    pub match_required: bool,
    pub max_length: i32,
    pub source: Option<ControlSource>,
    // A VBA edit to RefEdit changes the picker until the linked cell changes.
    pub refedit_baseline: Option<String>,
}

#[derive(Clone)]
pub(crate) struct ControlSource {
    pub address: String,
    pub cell: Option<(SlideId, u32, u32)>,
}

#[path = "vba_host/program_forms.rs"]
mod program_forms;

pub(crate) mod form_viewport;
#[path = "vba_host/form_fonts.rs"]
pub(crate) mod form_fonts;

#[path = "vba_host/form_binding.rs"]
pub(crate) mod form_binding;

impl ControlSource {
    fn text_from(sheet: &Sheet, row: u32, column: u32) -> String {
        match sheet.cell(row, column).map(|cell| &cell.value) {
            None | Some(CellValue::Empty) => String::new(),
            Some(CellValue::Text(text)) => text.clone(),
            Some(CellValue::Number(number)) => number.to_string(),
            Some(CellValue::Bool(value)) => if *value { "True" } else { "False" }.into(),
            Some(CellValue::Error(error)) => error.to_string(),
        }
    }

    fn bound_value(control: &RuntimeControl, sheet: &Sheet, row: u32, column: u32) -> String {
        if control.kind.has_text_value() {
            return Self::text_from(sheet, row, column);
        }
        if let ControlKind::Numeric(settings) = control.kind {
            let value = match sheet.cell(row, column).map(|cell| &cell.value) {
                Some(CellValue::Number(n)) => *n,
                Some(CellValue::Bool(true)) => -1.,
                Some(CellValue::Text(text)) => text.trim().parse().unwrap_or(0.),
                _ => 0.,
            };
            let bounds = settings.bounds();
            return (value.round_ties_even() as i32)
                .clamp(*bounds.start(), *bounds.end()).to_string();
        }
        let checked = match sheet.cell(row, column).map(|cell| &cell.value) {
            None | Some(CellValue::Empty) => (!control.triple_state).then_some(false),
            Some(CellValue::Bool(value)) => Some(*value),
            Some(CellValue::Number(value)) => Some(*value != 0.),
            Some(CellValue::Text(value)) if value.eq_ignore_ascii_case("true") || value == "1" => Some(true),
            Some(CellValue::Text(value)) if value.eq_ignore_ascii_case("false") || value == "0" => Some(false),
            _ => None,
        };
        RuntimeControl::selected_text(checked).into()
    }
}

impl TextEditing {
    pub(crate) fn reaches_input_limit(&self, previous: &str, next: &str) -> bool {
        self.auto_tab && self.max_length > 0
            && previous.encode_utf16().count() < self.max_length as usize
            && next.encode_utf16().count() == self.max_length as usize
    }

    pub fn limit_user_input(&self, text: &mut String) {
        if self.max_length == 0 {
            return;
        }
        let mut remaining = self.max_length as usize;
        for (index, ch) in text.char_indices() {
            let length = ch.len_utf16();
            if length > remaining {
                text.truncate(index);
                return;
            }
            remaining -= length;
        }
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum FormControlState {
    DesignTime,
    Added,
    Detached,
}

#[derive(Clone)]
pub(crate) struct RuntimeControl {
    pub state: FormControlState,
    pub parent: Option<usize>,
    pub name: String,
    pub kind: ControlKind,
    pub caption: String,
    pub value: String,
    pub triple_state: bool,
    pub group: String,
    pub tag: String,
    pub tooltip: String,
    pub list: Option<ListBox>,
    pub editing: TextEditing,
    pub tab_index: i16,
    pub tab_stop: bool,
    pub tabs: Option<FormTabStrip>,
    pub picture: Option<FormPicture>,
    pub width: f64,
    pub height: f64,
    pub left: f64,
    pub top: f64,
    pub visible: bool,
    pub enabled: bool,
}

#[derive(Clone)]
pub(crate) struct FormPicture {
    pub(crate) empty_handle: Option<ObjectHandle>,
    pub metrics: Option<PictureMetrics>,
    pub raster: Option<Arc<gpui_kit::RenderImage>>,
    pub pixel_size: (u32, u32),
    pub size_mode: u8,
    pub alignment: u8,
    pub bordered: bool,
    pub special_effect: u8,
    pub auto_size: bool,
    pub tiled: bool,
    pub tile_block: std::sync::OnceLock<(Arc<gpui_kit::RenderImage>, (u32, u32))>,
    pub opaque: bool,
    pub border_color: u32,
    pub back_color: u32,
}

impl Default for FormPicture {
    fn default() -> Self {
        Self {
            empty_handle: None,
            metrics: None,
            raster: None,
            pixel_size: (0, 0),
            size_mode: 0,
            alignment: 2,
            bordered: true,
            special_effect: 0,
            auto_size: false,
            tiled: false,
            tile_block: Default::default(),
            opaque: true,
            border_color: 0x8000_0006,
            back_color: 0x8000_000f,
        }
    }
}

impl FormPicture {
    fn set_display(&mut self, name: &str, value: Value) -> Result<(), HostError> {
        let property = range_geometry_argument(Some(&value))?;
        if name == "picturesizemode"
            && let Some(mode @ (0 | 1 | 3)) = property
        {
            self.size_mode = mode as u8;
        } else if name == "picturealignment"
            && let Some(alignment @ 0..=4) = property
        {
            self.alignment = alignment as u8;
        } else {
            return Err(HostError::new(380, "Invalid Image display property"));
        }
        Ok(())
    }

    fn empty_ole() -> Self {
        Self {
            metrics: Some(PictureMetrics {
                kind: 0,
                width: 0,
                height: 0,
            }),
            ..Self::default()
        }
    }

    pub(crate) fn natural_size(&self) -> (f64, f64) {
        (
            f64::from(self.pixel_size.0) * 0.75,
            f64::from(self.pixel_size.1) * 0.75,
        )
    }
}

pub(crate) fn form_color_rgb(color: u32) -> Option<u32> {
    match color {
        0..=0x00ff_ffff | 0x0200_0000..=0x02ff_ffff => Some(color.swap_bytes() >> 8),
        0x8000_0000..=0x8000_001e => {
            #[cfg(windows)]
            {
                use windows::Win32::{Graphics::Gdi::HPALETTE, System::Ole::OleTranslateColor};
                // A null palette requests the current Windows system color.
                unsafe { OleTranslateColor(color, HPALETTE::default()) }
                    .ok()
                    .map(|color| color.0.swap_bytes() >> 8)
            }
            #[cfg(not(windows))]
            ibis_formats::ppt::windows_system_color(color as u8)
        }
        _ => None,
    }
}

pub(crate) const LOAD_PICTURE_PARAMETERS: [&str; 4] = ["filename", "widthdesired", "heightdesired", "flags"];

pub(crate) fn picture_screen_dpi() -> (u32, u32) {
    #[cfg(windows)]
    {
        use windows::Win32::Graphics::Gdi::{
            GetDC, GetDeviceCaps, LOGPIXELSX, LOGPIXELSY, ReleaseDC,
        };
        // A screen DC reports the mapping used for raster-to-HIMETRIC conversion.
        unsafe {
            let dc = GetDC(None);
            if !dc.is_invalid() {
                let x = GetDeviceCaps(Some(dc), LOGPIXELSX);
                let y = GetDeviceCaps(Some(dc), LOGPIXELSY);
                ReleaseDC(None, dc);
                if x > 0 && y > 0 {
                    return (x as u32, y as u32);
                }
            }
        }
    }
    (96, 96)
}

struct PictureObject {
    raster: Option<Arc<gpui_kit::RenderImage>>,
    size: (u32, u32),
    metrics: PictureMetrics,
}

/// OLE picture dimensions use hundredths of a millimetre, independently of preview scale.
#[derive(Clone, Copy, Debug)]
pub(crate) struct PictureMetrics {
    pub kind: i16,
    pub width: i32,
    pub height: i32,
}

#[derive(Clone)]
pub(crate) struct FormTabStrip {
    pub items: Vec<FormTab>,
    pub next_id: u32,
    pub selected: i32,
    pub orientation: u8,
    pub multi_row: bool,
    pub style: u8,
    pub fixed_width: f64,
    pub fixed_height: f64,
}

#[derive(Clone)]
pub(crate) struct FormTab {
    pub id: u32,
    pub created_at_runtime: bool,
    pub name: String,
    pub caption: String,
    pub tooltip: String,
    pub tag: String,
    pub accelerator: String,
    pub page: Option<usize>,
    pub transition_effect: u8,
    pub transition_period: u16,
    pub enabled: bool,
    pub visible: bool,
}

#[derive(Clone)]
pub(crate) struct RuntimeForm {
    pub tag: String,
    pub(crate) font: Option<form_fonts::FormFont>,
    pub name: String,
    pub caption: String,
    pub width: f64,
    pub height: f64,
    pub controls: Vec<RuntimeControl>,
    pub close_requested: bool,
    pub(crate) visibility: FormVisibility,
    pub abrupt_end: bool,
    pub return_integer: Option<(ObjectHandle, i16)>,
    pub(crate) focus: FormControlFocus,
}

impl fmt::Debug for RuntimeForm {
    fn fmt(&self, formatter: &mut fmt::Formatter<'_>) -> fmt::Result {
        formatter.debug_struct("RuntimeForm").field("name", &self.name)
            .field("controls", &self.controls.len()).finish_non_exhaustive()
    }
}

#[derive(Clone, Default)]
pub(crate) struct FormVisibility {
    pub(crate) background: FormPicture,
    pub(crate) tab_cycles: BTreeSet<Option<usize>>,
    pub(crate) viewports: BTreeMap<Option<usize>, form_viewport::FormViewport>,
    pub(crate) active: bool,
    pub(crate) activation_pending: bool,
    pub(crate) modeless: bool,
    pub(crate) modeless_by_default: bool,
    pub(crate) hide_requested: bool,
    pub(crate) pointer_procedures: BTreeSet<String>,
    pub(crate) page_transitions: BTreeMap<usize, FormPageTransition>,
    transition_generation: u64,
    modal_drag: Option<(usize, i32)>,
}

#[derive(Clone, Copy)]
pub(crate) struct FormPageTransition {
    pub(crate) outgoing: usize,
    pub(crate) incoming: usize,
    pub(crate) direction: (i8, i8),
    pub(crate) push: bool,
    pub(crate) duration: std::time::Duration,
    pub(crate) started: std::time::Instant,
    pub(crate) generation: u64,
}

impl FormVisibility {
    fn visible(&self) -> bool {
        self.active && !self.hide_requested
    }

    pub(crate) fn select_tab(&mut self, control: usize, tabs: &mut FormTabStrip, next: i32) -> bool {
        if tabs.selected == next { return false; }
        let previous = std::mem::replace(&mut tabs.selected, next);
        self.page_transitions.remove(&control);
        if !self.visible() { return true; }
        let Some(outgoing) = tabs.items.get(previous as usize).and_then(|tab| tab.page) else { return true; };
        let Some((tab, incoming)) = tabs.items.get(next as usize).filter(|tab| tab.visible).and_then(|tab| Some((tab, tab.page?))) else { return true; };
        if tab.transition_period == 0 { return true; }
        let direction = match tab.transition_effect {
            1 | 9 => (0, 1),
            2 => (-1, 1),
            3 | 10 => (-1, 0),
            4 => (-1, -1),
            5 | 11 => (0, -1),
            6 => (1, -1),
            7 | 12 => (1, 0),
            8 => (1, 1),
            _ => return true,
        };
        self.transition_generation = self.transition_generation.wrapping_add(1);
        self.page_transitions.insert(control, FormPageTransition {
            outgoing,
            incoming,
            direction,
            push: tab.transition_effect >= 9,
            started: std::time::Instant::now(),
            duration: std::time::Duration::from_millis(u64::from(tab.transition_period)),
            generation: self.transition_generation,
        });
        true
    }
}

#[derive(Clone, Default)]
pub(crate) struct FormControlFocus {
    active: Option<usize>,
    requested: Option<usize>,
    requested_selection: Option<FormFocusSelection>,
    entered: Option<usize>,
    value_before_update: Option<program_forms::FormEditValue>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum FormFocusSelection {
    Tab,
    End,
    EditRange { start: usize, end: usize },
}

impl RuntimeForm {
    fn form_container(&self, object: ObjectHandle, index: Option<usize>) -> Option<Option<usize>> {
        if object == FORM_OBJECT {
            Some(None)
        } else {
            index.filter(|&index| {
                self.contains_control(index)
                    && matches!(self.controls[index].kind, ControlKind::Frame | ControlKind::Page)
            }).map(Some)
        }
    }

    pub(crate) fn bind_workbook(
        &mut self, workbook: &ibis_doc_model::Presentation, worksheet: SlideId,
    ) -> Result<(), String> {
        for control in &mut self.controls {
            if let Some(source) = &mut control.editing.source {
                source.cell = Some(
                    form_binding::resolve_cell(workbook, worksheet, &source.address).map_err(
                        |error| format!("UserForm {}.ControlSource: {error}", control.name),
                    )?,
                );
            }
            if let Some(list) = &mut control.list {
                if !list.row_source().is_empty() {
                    let source = list.row_source().to_owned();
                    form_binding::populate_rows(workbook, worksheet, &source, list).map_err(
                        |error| format!("UserForm {}.RowSource: {}", control.name, error.message),
                    )?;
                }
                list.restore_bound_value(&control.value)
                    .map_err(|error| format!("UserForm {}.Value: {error}", control.name))?;
            }
        }
        self.refresh_control_sources(workbook);
        Ok(())
    }

    pub(crate) fn take_requested_focus(&mut self) -> Option<usize> {
        self.take_requested_focus_with_selection().map(|(index, _)| index)
    }

    pub(crate) fn take_requested_focus_with_selection(&mut self) -> Option<(usize, Option<FormFocusSelection>)> {
        let selection = self.focus.requested_selection.take();
        let index = self.focus.requested.take().filter(|&index| self.control_enabled(index))?;
        Some((index, selection))
    }

    pub(crate) fn schedule_auto_tab(&mut self, index: usize) {
        if self.focus.active == Some(index) && self.focus.requested.is_none() {
            self.focus.requested = crate::vba_inspector::live_form::form_tab_target(self, Some(index), false)
                .filter(|&target| target != index);
            self.focus.requested_selection = self.focus.requested.map(|_| FormFocusSelection::Tab);
        }
    }

    pub(crate) fn request_control_focus(&mut self, index: usize) -> bool {
        let Some(target) = self.control_focus_target(index) else {
            return false;
        };
        self.focus.active = Some(target);
        self.focus.requested = Some(target);
        self.focus.requested_selection = None;
        true
    }

    pub(crate) fn request_control_edit_range(&mut self, index: usize, range: std::ops::Range<usize>) {
        if self.focus.requested.is_none_or(|pending| pending == index) && self.request_control_focus(index) {
            self.focus.requested_selection = Some(FormFocusSelection::EditRange { start: range.start, end: range.end });
        }
    }

    pub(crate) fn observe_control_focus(&mut self, index: Option<usize>) {
        self.focus.active = index.or(self.focus.active).filter(|&index| {
            self.controls[index].kind.can_take_focus() && self.control_enabled(index)
        });
    }

    fn enter_control(&mut self, index: usize) -> Option<String> {
        if self.focus.entered == Some(index)
            || !self.control_enabled(index)
            || !self.controls[index].kind.can_take_focus()
        {
            return None;
        }
        self.focus.active = Some(index);
        self.focus.entered = Some(index);
        self.focus.value_before_update = None;
        Some(format!("{}_Enter", self.controls[index].name))
    }

    pub(crate) fn active_control(&self, container: Option<usize>) -> Option<usize> {
        let mut index = self
            .focus
            .active
            .filter(|&index| self.control_enabled(index))?;
        loop {
            let parent = self.controls[index].parent;
            if parent == container {
                return Some(index);
            }
            index = parent?;
        }
    }

    pub(crate) fn control_source_changes(
        &self,
        presentation: &ibis_doc_model::Presentation,
    ) -> Vec<(usize, String)> {
        self.controls.iter().enumerate().filter_map(|(index, control)| {
            let (worksheet, row, column) = control.editing.source.as_ref()?.cell?;
            let sheet = ibis_doc_model::sheet_calc::worksheet_by_id(presentation, worksheet)?;
            let value = ControlSource::bound_value(control, sheet, row, column);
            let baseline = control.editing.refedit_baseline.as_ref().unwrap_or(&control.value);
            (*baseline != value).then_some((index, value))
        }).collect()
    }

    pub(crate) fn refresh_control_sources(&mut self, presentation: &ibis_doc_model::Presentation) {
        for (index, value) in self.control_source_changes(presentation) {
            self.controls[index].editing.refedit_baseline = None;
            self.controls[index].value = value;
        }
    }

    pub(crate) fn refresh_row_sources(
        &mut self,
        presentation: &ibis_doc_model::Presentation,
    ) -> (bool, Option<String>) {
        let mut changed = false;
        let mut problem = None;
        for control in &mut self.controls {
            if let Some(list) = &mut control.list {
                match form_binding::refresh_rows(presentation, list) {
                    Ok(refreshed) => changed |= refreshed,
                    Err(error) if problem.is_none() => {
                        problem = Some(format!("{}.RowSource: {}", control.name, error.message));
                    }
                    Err(_) => {}
                }
            }
        }
        (changed, problem)
    }

    pub(crate) fn begin_key_event(&mut self, code: i16) -> Result<Value, HostError> {
        let identity = NEXT_RETURN_INTEGER
            .try_update(Ordering::Relaxed, Ordering::Relaxed, |id| {
                (id < program_forms::RETURN_BOOLEAN_START).then_some(id + 1)
            })
            .map_err(|_| HostError::new(28, "VBA form event argument budget exceeded"))?;
        let handle = ObjectHandle(identity);
        self.return_integer = Some((handle, code));
        Ok(Value::Object(handle))
    }

    pub(crate) fn finish_key_event(&mut self) -> Option<i16> {
        self.return_integer.take().map(|(_, code)| code)
    }

    fn contains_control(&self, index: usize) -> bool {
        let Some(control) = self.controls.get(index) else {
            return false;
        };
        if control.state == FormControlState::Detached {
            return false;
        }
        control.parent.is_none_or(|parent| {
            (control.kind != ControlKind::Page
                || self.controls[parent]
                    .tabs
                    .as_ref()
                    .is_some_and(|tabs| tabs.items.iter().any(|tab| tab.page == Some(index))))
                && self.contains_control(parent)
        })
    }

    fn child_controls(&self, parent: Option<usize>) -> impl Iterator<Item = (usize, &RuntimeControl)> {
        self.controls.iter().enumerate().filter(move |(index, control)| {
            control.parent == parent && self.contains_control(*index)
        })
    }

    fn control_focus_target(&self, index: usize) -> Option<usize> {
        let kind = self.controls[index].kind;
        if !kind.can_take_focus() || !self.control_enabled(index) {
            return None;
        }
        if kind != ControlKind::Frame {
            return Some(index);
        }
        let target = self
            .child_controls(Some(index))
            .filter(|(child, control)| control.kind.can_take_focus() && self.control_enabled(*child))
            .min_by_key(|(_, control)| (control.tab_index < 0, control.tab_index))
            .and_then(|(child, _)| self.control_focus_target(child));
        Some(target.unwrap_or(index))
    }

    fn set_tab_index(&mut self, index: usize, requested: usize) {
        let parent = self.controls[index].parent;
        let mut order: Vec<_> = self
            .controls
            .iter()
            .enumerate()
            .filter_map(|(other, control)| {
                (other != index
                    && control.parent == parent
                    && control.kind != ControlKind::Page
                    && self.contains_control(other))
                .then_some(other)
            })
            .collect();
        order.sort_by_key(|&other| {
            let index = self.controls[other].tab_index;
            (index < 0, index)
        });
        order.insert(requested.min(order.len()), index);
        for (tab_index, control) in order.into_iter().enumerate() {
            self.controls[control].tab_index = tab_index as i16;
        }
    }

    pub fn control_enabled(&self, index: usize) -> bool {
        let control = &self.controls[index];
        if control.state == FormControlState::Detached {
            return false;
        }
        if control.kind == ControlKind::Page
            && !control
                .parent
                .and_then(|parent| self.controls[parent].tabs.as_ref())
                .and_then(|tabs| tabs.items.get(tabs.selected as usize))
                .is_some_and(|tab| tab.page == Some(index) && tab.visible && tab.enabled)
        {
            return false;
        }
        control.enabled
            && control.visible
            && control
                .parent
                .is_none_or(|parent| self.control_enabled(parent))
    }

    pub fn select_control(&mut self, index: usize, selected: Option<bool>) -> Vec<usize> {
        let control = &mut self.controls[index];
        let previous = control.selected();
        let is_option = control.kind == ControlKind::OptionButton;
        let group = control.group.clone();
        let parent = control.parent;
        let mut changed = Vec::new();
        if is_option && selected == Some(true) {
            for (other, control) in self.controls.iter_mut().enumerate() {
                if other != index
                    && control.state != FormControlState::Detached
                    && control.kind == ControlKind::OptionButton
                    && control.parent == parent
                    && control.group.eq_ignore_ascii_case(&group)
                    && control.selected() == Some(true)
                {
                    control.select(Some(false));
                    changed.push(other);
                }
            }
        }
        if previous != selected {
            self.controls[index].select(selected);
            changed.push(index);
        }
        changed
    }
}

fn is_return_integer(object: ObjectHandle) -> bool {
    (RETURN_INTEGER_BASE..program_forms::RETURN_BOOLEAN_START).contains(&object.0)
        && !form_viewport::is_return_single(object)
}

fn is_form_event_value(object: ObjectHandle) -> bool {
    is_return_integer(object) || program_forms::is_return_boolean(object)
        || form_viewport::is_return_single(object)
}

impl RuntimeControl {
    pub(crate) fn page(parent: usize, tab: &FormTab, width: f64, height: f64) -> Self {
        Self {
            state: if tab.created_at_runtime { FormControlState::Added } else { FormControlState::DesignTime },
            parent: Some(parent),
            name: tab.name.clone(),
            kind: ControlKind::Page,
            caption: tab.caption.clone(),
            value: String::new(),
            triple_state: false,
            group: String::new(),
            tag: tab.tag.clone(),
            tooltip: tab.tooltip.clone(),
            list: None,
            editing: TextEditing::default(),
            tab_index: -1,
            tab_stop: false,
            picture: None,
            tabs: None,
            width,
            height,
            left: 0.,
            top: 0.,
            visible: true,
            enabled: true,
        }
    }

    pub fn input_text(&self) -> Option<std::borrow::Cow<'_, str>> {
        match self.kind {
            kind if kind.has_text_value() => Some(std::borrow::Cow::Borrowed(self.value.as_str())),
            ControlKind::ComboBox { editable: true } => self.list.as_ref().map(ListBox::text),
            _ => None,
        }
    }

    pub fn numeric_value(&self) -> i32 {
        self.value.parse().expect("parsed UserForm numeric value")
    }

    pub fn selected(&self) -> Option<bool> {
        match self.value.as_str() {
            "1" => Some(true),
            "0" | "" => Some(false),
            _ => None,
        }
    }

    pub(crate) fn toggle_click_value(&self) -> Option<bool> {
        match (self.selected(), self.triple_state) {
            (Some(false), _) | (None, false) => Some(true),
            (Some(true), true) => None,
            (Some(true), false) | (None, true) => Some(false),
        }
    }

    pub fn select(&mut self, selected: Option<bool>) {
        self.value = Self::selected_text(selected).into();
    }

    fn selected_text(selected: Option<bool>) -> &'static str {
        match selected {
            Some(true) => "1",
            Some(false) => "0",
            None => "Null",
        }
    }
}

pub(crate) type ReferenceConstants = Arc<BTreeMap<String, i32>>;

#[derive(Clone, Default)]
pub(crate) struct VbaStatusBar(Rc<RefCell<Option<Value>>>);

impl VbaStatusBar {
    fn value(&self) -> Value {
        self.0.borrow().clone().unwrap_or(Value::Boolean(false))
    }

    fn set(&self, value: Value) -> Result<(), HostError> {
        let text = match value {
            Value::Boolean(false) => None,
            value @ (Value::Text(_) | Value::Utf16(_) | Value::ByteString(_)) => Some(value),
            Value::Null => return Err(HostError::new(94, "Invalid use of Null")),
            _ => return Err(HostError::new(13, "StatusBar requires text or Boolean False")),
        };
        *self.0.borrow_mut() = text;
        Ok(())
    }

    pub(crate) fn text(&self) -> Option<String> {
        match self.0.borrow().as_ref()? {
            Value::Text(text) => Some(text.clone()),
            Value::Utf16(units) => Some(String::from_utf16_lossy(units)),
            Value::ByteString(bytes) => Some(char::decode_utf16(
                bytes.as_chunks::<2>().0.iter().copied().map(u16::from_le_bytes),
            ).map(|ch| ch.unwrap_or(char::REPLACEMENT_CHARACTER)).collect()),
            _ => None,
        }
    }

    pub(crate) fn clear(&self) {
        *self.0.borrow_mut() = None;
    }
}

pub(crate) struct WorkbookMacro {
    session: Session,
    project: BTreeMap<String, Session>,
    ranges: Rc<RefCell<RangeObjects>>,
    entry_source: Option<(String, Arc<str>)>,
    document_source: Option<(String, Arc<str>)>,
    tracing: bool,
    project_trace: Option<ibis_vba::ExecutionTrace>,
    reference_constants: ReferenceConstants,
}

impl WorkbookMacro {
    pub(crate) fn allow_modeless_forms(&self, allow: bool) {
        self.ranges.borrow_mut().allow_modeless_forms = allow;
    }

    pub(crate) fn modeless_forms(&self) -> Vec<(u64, RuntimeForm)> {
        self.ranges.borrow_mut().program_forms.snapshots()
    }

    pub(crate) fn set_form_designs(&self, designs: program_forms::Designs) {
        self.ranges.borrow_mut().program_forms.designs = Some(Arc::new(designs));
    }

    pub(crate) fn set_reference_constants(&mut self, constants: ReferenceConstants) {
        self.reference_constants = constants;
    }

    pub(crate) fn uses_reference_constants(&self, constants: &ReferenceConstants) -> bool {
        self.reference_constants == *constants
    }

    pub(crate) fn selection(&self) -> Option<WorkbookSelection> {
        self.ranges.borrow().selection.clone()
    }

    pub(crate) fn set_selection(&self, selection: Option<WorkbookSelection>) {
        self.ranges.borrow_mut().set_selection(selection);
    }

    pub(crate) fn set_workbook_source(&self, source: Option<Arc<ibis_formats::Source>>) {
        self.ranges.borrow_mut().set_workbook_source(source);
    }

    pub(crate) fn created_chart(&self) -> bool {
        self.ranges.borrow().created_chart
    }

    pub(crate) fn share_search_options(&self, options: SharedSearchOptions) {
        self.ranges.borrow_mut().search_options = options;
    }

    pub(crate) fn share_status_bar(&self, status_bar: VbaStatusBar) {
        self.ranges.borrow_mut().status_bar = status_bar;
    }

    pub(crate) fn share_save_requests(&self, requests: workbook_save::VbaSaveRequests) {
        self.ranges.borrow_mut().save_requests = requests;
    }

    pub(crate) fn share_selection_history(&self, history: Rc<RefCell<SelectionHistory>>) {
        self.ranges.borrow_mut().previous_selections = history;
    }

    pub(crate) fn load(source: &str) -> Result<Self, WorkbookMacroError> {
        let module = parse_module_with_bindings(source, &[], &[], &workbook_compile_bindings())
            .map_err(WorkbookMacroError::Source)?;
        let mut runner = Self::load_parsed_with_bindings(&module, &[], &[])?;
        runner.allow_legacy_auto_macros();
        Ok(runner)
    }

    pub(crate) fn allow_legacy_auto_macros(&mut self) {
        self.session.allow_host_project_entries();
    }

    #[cfg(test)]
    pub(crate) fn load_with_bindings(
        source: &str,
        classes: &[(&str, Module)],
        automation: &[AutomationClass],
    ) -> Result<Self, WorkbookMacroError> {
        let module = parse_module_with_bindings(source, &[], &[], &workbook_compile_bindings())
            .map_err(WorkbookMacroError::Source)?;
        Self::load_parsed_with_bindings(&module, classes, automation)
    }

    pub(crate) fn load_parsed_with_bindings(
        module: &Module,
        classes: &[(&str, Module)],
        automation: &[AutomationClass],
    ) -> Result<Self, WorkbookMacroError> {
        let session = module
            .load_with_bindings(classes, automation)
            .map_err(WorkbookMacroError::Runtime)?;
        Ok(Self {
            session,
            project: BTreeMap::new(),
            ranges: Rc::default(),
            entry_source: None,
            document_source: None,
            tracing: false,
            project_trace: None,
            reference_constants: Default::default(),
        })
    }

    pub(crate) fn set_document_source(&mut self, name: &str, source: &str) {
        self.document_source = Some((name.to_lowercase(), Arc::from(source)));
        self.session.set_project_name(name);
    }

    pub(crate) fn attach_standard_modules(
        &mut self,
        entry_name: &str,
        entry_source: &str,
        modules: Vec<(&str, Module)>,
        classes: &[(&str, Module)],
        automation: &[AutomationClass],
    ) -> Result<(), WorkbookMacroError> {
        self.session.set_project_name(entry_name);
        self.entry_source = Some((entry_name.to_lowercase(), Arc::from(entry_source)));
        for (name, module) in modules {
            let mut session = module
                .load_with_bindings(classes, automation)
                .map_err(WorkbookMacroError::Runtime)?;
            session.set_project_name(name);
            session.allow_host_project_entries();
            if self.project.insert(name.to_lowercase(), session).is_some() {
                return Err(WorkbookMacroError::Runtime(RuntimeError::new(
                    35,
                    None,
                    format!("Duplicate VBA module name: {name}"),
                )));
            }
        }
        Ok(())
    }

    pub(crate) fn set_tracing(&mut self, enabled: bool) {
        self.tracing = enabled;
        self.project_trace = None;
        self.session.set_tracing(enabled);
    }

    pub(crate) fn execution_trace(&self) -> Option<&ibis_vba::ExecutionTrace> {
        self.project_trace
            .as_ref()
            .or_else(|| self.session.execution_trace())
    }

    pub(crate) fn may_handle_application_events(&self) -> bool {
        self.session.may_handle_connection_point("Application")
            || self.project.values().any(|session| session.may_handle_connection_point("Application"))
    }

    pub(crate) fn has_procedure(&self, name: &str) -> bool {
        self.session.has_procedure(name)
    }

    pub(crate) fn invoke(
        &mut self,
        document: &mut Document,
        worksheet: SlideId,
        name: &str,
        arguments: &[Value],
    ) -> Result<Evaluation, WorkbookMacroError> {
        let result = self.invoke_entry(
            document, worksheet, name, arguments, &mut true, None, None, None, None,
        );
        self.ranges.borrow_mut().environment.end_of_macro();
        result
    }

    pub(crate) fn invoke_debugger(
        &mut self,
        document: &mut Document,
        worksheet: SlideId,
        name: &str,
        debugger: &mut (dyn ibis_vba::Debugger + 'static),
        dialogs: &mut (dyn DebugDialogs + 'static),
    ) -> Result<Evaluation, WorkbookMacroError> {
        self.invoke_entry(
            document,
            worksheet,
            name,
            &[],
            &mut true,
            None,
            None,
            Some(debugger),
            Some(dialogs),
        )
    }

    pub(crate) fn invoke_form(
        &mut self,
        document: &mut Document,
        worksheet: SlideId,
        name: &str,
        form: &mut RuntimeForm,
        events_enabled: &mut bool,
    ) -> Result<Evaluation, WorkbookMacroError> {
        self.invoke_form_with_arguments(document, worksheet, name, &[], form, events_enabled)
    }

    pub(crate) fn invoke_form_with_arguments(
        &mut self,
        document: &mut Document,
        worksheet: SlideId,
        name: &str,
        arguments: &[Value],
        form: &mut RuntimeForm,
        events_enabled: &mut bool,
    ) -> Result<Evaluation, WorkbookMacroError> {
        self.invoke_entry(
            document,
            worksheet,
            name,
            arguments,
            events_enabled,
            Some(form),
            None,
            None,
            None,
        )
    }

    pub(crate) fn invoke_form_query_close(
        &mut self,
        document: &mut Document,
        worksheet: SlideId,
        close_mode: i16,
        form: &mut RuntimeForm,
        events_enabled: &mut bool,
    ) -> Result<bool, WorkbookMacroError> {
        let mut arguments = [Value::Integer(0), Value::Integer(close_mode)];
        self.invoke_entry(
            document,
            worksheet,
            "UserForm_QueryClose",
            &[],
            events_enabled,
            Some(form),
            Some(&mut arguments),
            None,
            None,
        )?;
        Ok(arguments[0] != Value::Integer(0))
    }

    #[allow(clippy::too_many_arguments)]
    fn invoke_entry(
        &mut self,
        document: &mut Document,
        worksheet: SlideId,
        name: &str,
        arguments: &[Value],
        events_enabled: &mut bool,
        form: Option<&mut RuntimeForm>,
        in_out: Option<&mut [Value]>,
        debugger: Option<&mut (dyn ibis_vba::Debugger + 'static)>,
        dialogs: Option<&mut (dyn DebugDialogs + 'static)>,
    ) -> Result<Evaluation, WorkbookMacroError> {
        let mut ranges = self.ranges.borrow_mut();
        let selection = ranges
            .selection
            .clone()
            .filter(|selection| document.presentation().slide(selection.worksheet).is_some());
        let active_worksheet = selection.as_ref().map_or(worksheet, |s| s.worksheet);
        let previous_selections = ranges.previous_selections.borrow().clone();
        let mut host = WorksheetHost {
            caller: None,
            staged: Document::new(document.presentation().clone()),
            reference_constants: self.reference_constants.clone(),
            book_name: document.file_name().unwrap_or("Book1").into(),
            book_path: document.file_path().map(str::to_owned),
            worksheet: active_worksheet,
            active_worksheet,
            commands: Vec::new(),
            pending_charts: Vec::new(),
            drawing_media_bytes: 0,
            note_changes: BTreeMap::new(),
            edit_range_changes: Default::default(),
            selection,
            sheet_selections: ranges.sheet_selections.clone(),
            last_goto: ranges.last_goto,
            previous_selections,
            scheduled_macros: ranges.scheduled_macros.clone(),
            clipboard: ranges.clipboard.clone(),
            selection_permissions: ranges.selection_permissions.clone(),
            ranges: &mut ranges,
            writes: 0,
            text_bytes: 0,
            range_combination_checks: 0,
            geometry_work: 0,
            pivot_source_cells: 0,
            find_work: MAX_FIND_PATTERN_WORK,
            events_enabled,
            display_alerts: true,
            saved_override: None,
            me: None,
            form: form.map(program_forms::Access::Borrowed),
            debugger,
            observer: None,
            dialogs,
            pending_events: Vec::new(),
            calculating_project: None,
            project_edits: Vec::new(),
            preceding_spills: BTreeMap::new(),
            iteration_seeds: BTreeMap::new(),
            deferred_calculations: None,
            auto_macro_context: false,
            form_scroll_callbacks: BTreeMap::new(),
            application_cancel: None,
            application_events: self.may_handle_application_events(),
            removed_control_events: Vec::new(),
            change_routes: BTreeMap::new(),
            calculate_routes: BTreeMap::new(),
            pivot_update_routes: BTreeMap::new(),
            selection_routes: BTreeMap::new(),
            activation_routes: BTreeMap::new(),
            workbook_activation: [false; 2],
            workbook_new_sheet: false,
            before_delete_routes: BTreeMap::new(),
            workbook_before_delete: false,
            deleting: BTreeSet::new(),
            added_sheets: 0,
            document,
            workbook_change: false,
            workbook_calculate: false,
            workbook_pivot_update: false,
            workbook_selection: false,
            event_scopes: Vec::new(),
        };
        if host.sheet(worksheet).is_err() {
            return Err(WorkbookMacroError::WorksheetUnavailable);
        }
        let result = match in_out {
            Some(arguments) => Session::dispatch_routed_with_project(
                BTreeMap::from([(MANUAL_MACRO_ROUTE, &mut self.session)]),
                Some((MANUAL_MACRO_ROUTE, name, arguments)),
                &mut self.project,
                &mut host,
            ),
            None => self
                .session
                .invoke_with_project(name, arguments, &mut self.project, &mut host),
        }
        .map_err(WorkbookMacroError::Runtime)?;
        if host
            .debugger
            .as_deref()
            .is_some_and(ibis_vba::Debugger::stop_requested)
        {
            return Err(WorkbookMacroError::Runtime(RuntimeError::new(
                18,
                None,
                "Execution stopped by the debugger",
            )));
        }
        host.commit(false)?;
        Ok(result)
    }
}

fn append_event_line(history: &mut std::collections::VecDeque<String>, line: &str) {
    if history.len() == 128 {
        history.pop_front();
    }
    let end = line.floor_char_boundary(line.len().min(4096));
    history.push_back(line[..end].to_owned());
}

fn local_vba_clock() -> (i32, f64) {
    struct Clock;
    impl Host for Clock {}
    Clock.local_clock()
}

fn scheduler_clock() -> i64 {
    let (day, seconds) = local_vba_clock();
    i64::from(day) * 86_400 + seconds as i64
}

pub(crate) fn application_workbook_event(procedure: &str) -> Option<&'static str> {
    match procedure {
        "Workbook_BeforeClose" => Some("WorkbookBeforeClose"),
        "Workbook_BeforeSave" => Some("WorkbookBeforeSave"),
        "Workbook_BeforePrint" => Some("WorkbookBeforePrint"),
        "Workbook_AfterSave" => Some("WorkbookAfterSave"),
        "Workbook_Activate" => Some("WorkbookActivate"),
        "Workbook_Deactivate" => Some("WorkbookDeactivate"),
        "Workbook_AddinInstall" => Some("WorkbookAddinInstall"),
        "Workbook_AddinUninstall" => Some("WorkbookAddinUninstall"),
        _ => None,
    }
}

fn application_sheet_event(workbook: &str) -> Option<&'static str> {
    Some(match workbook {
        "Workbook_Open" => "WorkbookOpen",
        "Workbook_NewSheet" => "WorkbookNewSheet",
        "Workbook_SheetChange" => "SheetChange",
        "Workbook_SheetCalculate" => "SheetCalculate",
        "Workbook_SheetPivotTableUpdate" => "SheetPivotTableUpdate",
        "Workbook_SheetSelectionChange" => "SheetSelectionChange",
        "Workbook_SheetActivate" => "SheetActivate",
        "Workbook_SheetDeactivate" => "SheetDeactivate",
        "Workbook_SheetBeforeRightClick" => "SheetBeforeRightClick",
        "Workbook_SheetBeforeDoubleClick" => "SheetBeforeDoubleClick",
        "Workbook_SheetBeforeDelete" => "SheetBeforeDelete",
        _ => return None,
    })
}

fn schedule_seconds(value: &Value, now: i64) -> Result<i64, HostError> {
    let Some(serial) = value.worksheet_number().filter(|days| (0.0..2_958_466.).contains(days)) else {
        return Err(HostError::new(13, "OnTime requires a date or time"));
    };
    let seconds = (serial * 86_400.).round_ties_even() as i64;
    Ok(if serial < 1. { now.div_euclid(86_400) * 86_400 + seconds } else { seconds })
}

const WORKBOOK_EVENT_ROUTE: u64 = 0;
const MANUAL_MACRO_ROUTE: u64 = u64::MAX;
const SWITCH_WORKSHEET: &str = "\0switch_worksheet";
const GOTO_SELECTION: &str = "\0goto_selection";
const DELETE_WORKSHEET: &str = "\0delete_worksheet";
pub(crate) const BEFORE_DELETE: (&str, &str) =
    ("Worksheet_BeforeDelete", "Workbook_SheetBeforeDelete");
const APPLICATION_BEFORE_DELETE: &str = "Application_SheetBeforeDelete";

fn is_before_delete(procedure: &str) -> bool {
    matches!(procedure, APPLICATION_BEFORE_DELETE)
        || procedure == BEFORE_DELETE.0
        || procedure == BEFORE_DELETE.1
}

fn boolean_control_value(value: Value) -> Result<Option<bool>, HostError> {
    Ok(match value {
        Value::Boolean(selected) => Some(selected),
        Value::Byte(value) => Some(value != 0),
        Value::Integer(value) => Some(value != 0),
        Value::Long(value) => Some(value != 0),
        Value::LongLong(value) => Some(value != 0),
        Value::Single(value) => Some(value != 0.),
        Value::Double(value) => Some(value != 0.),
        Value::Empty => Some(false),
        Value::Null => None,
        _ => return Err(HostError::new(13, "Invalid Boolean control value")),
    })
}

// Live tracing observes an already-enabled event. Only an isolated debug run
// uses the copy-specific restrictions and the worker's dialog channel.
pub(crate) enum ExecutionMonitor<'a> {
    Live(&'a mut (dyn ibis_vba::Debugger + 'static)),
    Copy {
        debugger: &'a mut (dyn ibis_vba::Debugger + 'static),
        dialogs: &'a mut (dyn DebugDialogs + 'static),
    },
}

pub(crate) enum WorkbookExecution<'a> {
    GridCalculation {
        edits: Vec<(SlideId, u32, u32)>,
        calculated: &'a mut Vec<SlideId>,
    },
    ConfirmedSheetDelete,
    PivotUpdates(Vec<(SlideId, String)>),
    UnloadProject { manual_runner: Option<&'a mut WorkbookMacro> },
    StandardEntry {
        module: String,
        procedure: String,
        arguments: Vec<Value>,
        caller: Option<addins::CallerContext<'a>>,
    },
    Event {
        procedures: (&'a str, &'a str),
        target: Vec<CellRange>,
        amend: bool,
    },
    CancellableEvent {
        procedures: (&'a str, &'a str),
        target: Vec<CellRange>,
        cancel: &'a mut bool,
    },
    WorkbookCallback {
        procedure: &'a str,
        arguments: Vec<Value>,
        cancel: Option<&'a mut bool>,
    },
    Procedure {
        runner: &'a mut WorkbookMacro,
        procedure: &'a str,
        form: Option<&'a mut RuntimeForm>,
        arguments: &'a mut [Value],
    },
    ProjectFormAction {
        runner: &'a mut WorkbookMacro,
        instance: u64,
        action: crate::vba_inspector::live_form::ModalFormAction,
    },
    PreviewViewport {
        runner: &'a mut WorkbookMacro,
        form: &'a mut RuntimeForm,
        action: crate::vba_inspector::live_form::ModalFormAction,
    },
    BoundControl {
        runner: &'a mut WorkbookMacro,
        form: &'a mut RuntimeForm,
        index: usize,
        input: BoundFormInput,
    },
}

pub(crate) enum BoundFormInput {
    Text(String),
    Toggle(Option<bool>),
    Numeric(i32, Option<&'static str>),
}

impl BoundFormInput {
    fn action(&self) -> Option<&'static str> {
        match self {
            Self::Toggle(Some(_)) => Some("Click"),
            Self::Numeric(_, event) => *event,
            _ => None,
        }
    }
}

type DialogSources = Arc<[(String, String, Arc<[(String, i16)]>)]>;

#[derive(Clone, Default)]
pub(crate) struct WorkbookEventRuntime {
    // A recompiled project can reuse range handles but must reject old worker results.
    generation: Rc<()>,
    pub(crate) dialog_sources: DialogSources,
    dispatch_epoch: Rc<std::cell::Cell<u64>>,
    pub(crate) reference_constants: ReferenceConstants,
    ranges: Rc<RefCell<RangeObjects>>,
    standards: Option<Rc<RefCell<StandardModules>>>,
}

#[derive(Default)]
struct StandardModules {
    sessions: BTreeMap<String, Session>,
    sources: BTreeMap<String, Arc<str>>,
}

type RestoreVariables = Box<dyn FnOnce(&mut Session) + Send>;
type ModuleState = ((String, Arc<str>), RestoreVariables);

pub(crate) struct DialogVariables {
    sources: DialogSources,
    forms: program_forms::DormantForms,
    standards: BTreeMap<String, (Arc<str>, RestoreVariables)>,
    sheets: BTreeMap<SlideId, ModuleState>,
    workbook: Option<ModuleState>,
    pub(crate) enabled: bool,
}

impl DialogVariables {
    pub(crate) fn matches(&self, runtime: &WorkbookEventRuntime, sheets: &BTreeMap<SlideId, WorkbookMacro>, workbook: Option<&WorkbookMacro>) -> bool {
        let Some(shared) = &runtime.standards else { return false };
        let modules = shared.borrow();
        self.sources == runtime.dialog_sources && self.standards.len() == modules.sessions.len()
            && self.standards.iter().all(|(name, (src, _))| modules.sources.get(name) == Some(src) && modules.sessions.contains_key(name))
            && self.sheets.len() == sheets.len()
            && self.sheets.iter().all(|(id, (src, _))| sheets.get(id).and_then(|runner| runner.document_source.as_ref()) == Some(src))
            && match (&self.workbook, workbook) {
                (None, None) => true,
                (Some((src, _)), Some(runner)) => runner.document_source.as_ref() == Some(src),
                _ => false,
            }
    }

    pub(crate) fn restore(self, runtime: &WorkbookEventRuntime, sheets: &mut BTreeMap<SlideId, WorkbookMacro>, workbook: Option<&mut WorkbookMacro>) {
        let mut modules = runtime.standards.as_ref().expect("validated project").borrow_mut();
        for (name, (_, restore)) in self.standards {
            restore(modules.sessions.get_mut(&name).expect("validated module"));
        }
        for (id, (_, restore)) in self.sheets {
            restore(&mut sheets.get_mut(&id).expect("validated worksheet").session);
        }
        if let (Some((_, restore)), Some(runner)) = (self.workbook, workbook) {
            restore(&mut runner.session);
        }
        runtime.ranges.borrow_mut().program_forms.restore_dormant(self.forms);
        runtime.dispatch_epoch.set(runtime.dispatch_epoch.get().wrapping_add(1));
    }
}

impl WorkbookEventRuntime {
    pub(crate) fn dispatch_epoch(&self) -> u64 {
        self.dispatch_epoch.get()
    }

    pub(crate) fn dialog_variables(
        &self, sheets: &BTreeMap<SlideId, WorkbookMacro>, workbook: Option<&WorkbookMacro>, enabled: bool,
    ) -> Option<DialogVariables> {
        let state = self.standards.as_ref()?.try_borrow().ok()?;
        let standards = state.sessions.iter().map(|(name, session)| {
            let restore: RestoreVariables = Box::new(session.suspended_dialog_variables()?);
            Some((name.clone(), (state.sources.get(name)?.clone(), restore)))
        }).collect::<Option<_>>()?;
        let capture = |runner: &WorkbookMacro| -> Option<ModuleState> {
            Some((runner.document_source.clone()?, Box::new(runner.session.suspended_dialog_variables()?)))
        };
        let sheets = sheets.iter().map(|(&id, runner)| Some((id, capture(runner)?))).collect::<Option<_>>()?;
        let workbook = match workbook { Some(runner) => Some(capture(runner)?), None => None };
        let forms = self.ranges.try_borrow().ok()?.program_forms.dormant()?;
        Some(DialogVariables { sources: self.dialog_sources.clone(), forms, standards, sheets, workbook, enabled })
    }

    // Pending UI work must not keep a closed project alive or inherit a later grant.
    pub(crate) fn project_guard(&self) -> impl Fn(&Self) -> bool + use<> {
        let original = Rc::downgrade(&self.generation);
        move |current| original.ptr_eq(&Rc::downgrade(&current.generation))
    }

    pub(crate) fn for_runner(runner: &WorkbookMacro) -> Self {
        Self {
            generation: Rc::default(),
            dialog_sources: Default::default(),
            dispatch_epoch: Rc::default(),
            ranges: Rc::clone(&runner.ranges),
            reference_constants: runner.reference_constants.clone(),
            standards: None,
        }
    }

    #[cfg(test)]
    pub(crate) fn set_regional_test_profile(&self, locale: &'static str, windows_formats: bool) {
        self.ranges.borrow_mut().regional_test_profile = Some((locale, windows_formats));
    }

    pub(crate) fn selection(&self) -> Option<WorkbookSelection> {
        self.ranges.borrow().selection.clone()
    }

    pub(crate) fn capture_debug_edits(&self) {
        self.ranges.borrow_mut().debug_edits = Some(Vec::new());
    }

    pub(crate) fn take_debug_edits(&self) -> Vec<Command> {
        self.ranges.borrow_mut().debug_edits.take().unwrap_or_default()
    }

    pub(crate) fn set_workbook_source(&self, source: Option<Arc<ibis_formats::Source>>) {
        self.ranges.borrow_mut().set_workbook_source(source);
    }

    pub(crate) fn has_worksheet_functions(&self) -> bool {
        self.standards.as_ref().is_some_and(|modules| {
            modules.borrow().sessions.values().any(|session| session.worksheet_functions().next().is_some())
        })
    }

    pub(crate) fn with_standard_modules(
        modules: Vec<(&str, &str, Module)>,
        classes: &[(&str, Module)],
        automation: &[AutomationClass],
    ) -> Result<Self, WorkbookMacroError> {
        let mut standards = StandardModules::default();
        for (name, source, module) in modules {
            let name = name.to_lowercase();
            let mut session = module
                .load_with_bindings(classes, automation)
                .map_err(WorkbookMacroError::Runtime)?;
            session.set_project_name(&name);
            session.allow_host_project_entries();
            if standards.sessions.insert(name.clone(), session).is_some() {
                return Err(WorkbookMacroError::Runtime(RuntimeError::new(
                    35,
                    None,
                    format!("Duplicate VBA module name: {name}"),
                )));
            }
            standards.sources.insert(name, Arc::from(source));
        }
        Ok(Self {
            standards: Some(Rc::new(RefCell::new(standards))),
            ..Self::default()
        })
    }

    pub(crate) fn mark_isolated_addin(&self) {
        self.ranges.borrow_mut().isolated_addin = true;
    }

    pub(crate) fn set_code_names(
        &self,
        workbook: Option<String>,
        worksheets: Vec<(SlideId, String)>,
    ) {
        let mut ranges = self.ranges.borrow_mut();
        ranges.workbook_code_name = workbook.filter(|name| !name.is_empty());
        ranges.worksheet_code_names = worksheets
            .into_iter()
            .filter(|(_, name)| !name.is_empty())
            .collect();
    }

    pub(crate) fn may_handle_application_events(&self) -> bool {
        self.standards.as_ref().is_some_and(|standards| {
            standards.borrow().sessions.values().any(|session| session.may_handle_connection_point("Application"))
        })
    }

    pub(crate) fn set_form_designs(&self, designs: program_forms::Designs) {
        self.ranges.borrow_mut().program_forms.designs = Some(Arc::new(designs));
    }

    pub(crate) fn share_objects_from(&mut self, other: &Self) {
        if !Rc::ptr_eq(&self.ranges, &other.ranges) {
            let designs = self.ranges.borrow().program_forms.designs.clone();
            self.ranges = Rc::clone(&other.ranges);
            if designs.is_some() {
                self.ranges.borrow_mut().program_forms.designs = designs;
            }
        }
    }

    pub(crate) fn bind(&self, runner: &mut WorkbookMacro) {
        if !Rc::ptr_eq(&runner.ranges, &self.ranges) {
            let designs = runner.ranges.borrow().program_forms.designs.clone();
            if designs.is_some() {
                self.ranges.borrow_mut().program_forms.designs = designs;
            }
            runner.ranges = Rc::clone(&self.ranges);
        }
    }

    pub(crate) fn set_selection(&self, selection: Option<WorkbookSelection>) {
        self.ranges.borrow_mut().set_selection(selection);
    }

    pub(crate) fn share_search_options(&self, options: SharedSearchOptions) {
        self.ranges.borrow_mut().search_options = options;
    }

    pub(crate) fn share_status_bar(&self, status_bar: VbaStatusBar) {
        self.ranges.borrow_mut().status_bar = status_bar;
    }

    #[cfg(test)]
    pub(crate) fn share_save_requests(&self, requests: workbook_save::VbaSaveRequests) {
        self.ranges.borrow_mut().save_requests = requests;
    }

    pub(crate) fn share_selection_history(&self, history: Rc<RefCell<SelectionHistory>>) {
        self.ranges.borrow_mut().previous_selections = history;
    }

    pub(crate) fn enable_scheduler(&self) {
        self.ranges.borrow_mut().scheduler_active = true;
    }

    pub(crate) fn disable_scheduler(&self) {
        let mut ranges = self.ranges.borrow_mut();
        ranges.scheduler_active = false;
        ranges.scheduled_macros.clear();
        ranges.key_assignments.clear();
    }

    /// What `Application.OnKey` made of `key`: `None` when the key is ibisOffice's,
    /// `Some(Ok(None))` when a macro disabled it, else the procedure to run.
    pub(crate) fn key_assignment(
        &self,
        key: &on_key::KeySpec,
    ) -> Option<Result<Option<(String, String)>, WorkbookMacroError>> {
        let assignment = self.ranges.borrow().key_assignments.get(key).cloned()?;
        let on_key::KeyAssignment::Run(name) = assignment else { return Some(Ok(None)) };
        let (module, procedure) = name.rsplit_once('.').map_or((None, name.as_str()), |(m, p)| (Some(m), p));
        let mut found = None;
        if let Some(standards) = &self.standards {
            for (name, session) in &standards.borrow().sessions {
                if module.is_none_or(|module| name.eq_ignore_ascii_case(module))
                    && session.has_public_parameterless_sub(procedure)
                {
                    if found.is_some() {
                        return Some(Err(WorkbookMacroError::Runtime(RuntimeError::new(1004, None, "Ambiguous OnKey procedure"))));
                    }
                    found = Some((name.to_owned(), procedure.to_owned()));
                }
            }
        }
        Some(found.map(Some).ok_or_else(|| {
            WorkbookMacroError::Runtime(RuntimeError::new(1004, None, format!("The OnKey procedure '{name}' could not run")))
        }))
    }

    pub(crate) fn next_scheduled_macro(&self) -> Result<Option<(String, String)>, WorkbookMacroError> {
        self.next_scheduled_macro_at(scheduler_clock())
    }

    pub(crate) fn next_scheduled_macro_at(&self, now: i64) -> Result<Option<(String, String)>, WorkbookMacroError> {
        let mut ranges = self.ranges.borrow_mut();
        let scheduled = &mut ranges.scheduled_macros;
        scheduled.retain(|_, latest| latest.is_none_or(|latest| latest >= now));
        let Some((key, _)) = scheduled.first_key_value().filter(|(key, _)| key.0 <= now) else {
            return Ok(None);
        };
        let key = key.clone();
        scheduled.remove(&key);
        let (_, name) = key;
        let (module, procedure) = name.rsplit_once('.').map_or((None, name.as_str()), |(m, p)| (Some(m), p));
        let mut found = None;
        if let Some(standards) = &self.standards {
            for (name, session) in &standards.borrow().sessions {
                if module.is_none_or(|module| name.eq_ignore_ascii_case(module))
                    && session.has_public_parameterless_sub(procedure)
                {
                    if found.is_some() {
                        return Err(WorkbookMacroError::Runtime(RuntimeError::new(1004, None, "Ambiguous OnTime procedure")));
                    }
                    found = Some((name.to_owned(), procedure.to_owned()));
                }
            }
        }
        found.map(Some).ok_or_else(|| WorkbookMacroError::Runtime(RuntimeError::new(1004, None, "The OnTime procedure could not run")))
    }

    pub(crate) fn public_standard_module(
        &self, procedure: &str, requested: Option<&str>, parameterless: bool,
    ) -> Result<Option<String>, WorkbookMacroError> {
        let Some(project) = &self.standards else { return Ok(None); };
        let state = project.borrow();
        let mut modules = state.sessions.iter().filter(|(name, session)| {
            requested.is_none_or(|requested| name.eq_ignore_ascii_case(requested)) && if parameterless {
                session.has_public_parameterless_sub(procedure)
            } else {
                session.has_public_callable(procedure)
            }
        });
        let first = modules.next().map(|(name, _)| name.clone());
        if modules.next().is_some() {
            return Err(WorkbookMacroError::Runtime(RuntimeError::new(1004, None,
                format!("Ambiguous VBA macro: {procedure}"))));
        }
        Ok(first)
    }

    pub(crate) fn auto_open_module(&self) -> Result<Option<String>, WorkbookMacroError> {
        let Some(project) = &self.standards else {
            return Ok(None);
        };
        let project = project.borrow();
        let mut modules = project
            .sessions
            .iter()
            .filter(|(_, session)| session.has_public_parameterless_sub("Auto_Open"));
        let first = modules.next().map(|(name, _)| name.clone());
        if modules.next().is_some() {
            return Err(WorkbookMacroError::Runtime(RuntimeError::new(
                35,
                None,
                "Ambiguous VBA macro name: Auto_Open",
            )));
        }
        Ok(first)
    }

    pub(crate) fn keep_event_output(&self, lines: &[String]) {
        let mut ranges = self.ranges.borrow_mut();
        for line in lines {
            append_event_line(&mut ranges.event_output, line);
        }
    }

    pub(crate) fn event_output(&self) -> String {
        self.ranges.borrow().event_output.iter().cloned().collect::<Vec<_>>().join("\n")
    }

    pub(crate) fn dispatch(
        &mut self,
        document: &mut Document,
        worksheet: SlideId,
        execution: WorkbookExecution<'_>,
        sheets: &mut BTreeMap<SlideId, WorkbookMacro>,
        workbook: Option<&mut WorkbookMacro>,
        enabled: &mut bool,
    ) -> Result<Evaluation, WorkbookMacroError> {
        self.dispatch_inner(document, worksheet, execution, sheets, workbook, enabled, None)
    }

    #[allow(clippy::too_many_arguments)]
    pub(crate) fn dispatch_inner(
        &mut self,
        document: &mut Document,
        worksheet: SlideId,
        mut execution: WorkbookExecution<'_>,
        sheets: &mut BTreeMap<SlideId, WorkbookMacro>,
        workbook: Option<&mut WorkbookMacro>,
        enabled: &mut bool,
        monitor: Option<ExecutionMonitor<'_>>,
    ) -> Result<Evaluation, WorkbookMacroError> {
        self.dispatch_epoch.set(self.dispatch_epoch.get().wrapping_add(1));
        let (debugger, dialogs, observer) = match monitor {
            None => (None, None, None),
            Some(ExecutionMonitor::Live(trace)) => (None, None, Some(trace)),
            Some(ExecutionMonitor::Copy { debugger, dialogs }) => (Some(debugger), Some(dialogs), None),
        };
        let record_output = matches!(&execution, WorkbookExecution::Event { .. }
            | WorkbookExecution::CancellableEvent { .. } | WorkbookExecution::WorkbookCallback { .. }
            | WorkbookExecution::ConfirmedSheetDelete | WorkbookExecution::PivotUpdates(_)
            | WorkbookExecution::UnloadProject { .. });
        let application_events = self.may_handle_application_events()
            || sheets.values().any(WorkbookMacro::may_handle_application_events)
            || workbook.as_ref().is_some_and(|runner| runner.may_handle_application_events())
            || match &execution {
                WorkbookExecution::Procedure { runner, .. }
                | WorkbookExecution::BoundControl { runner, .. }
                | WorkbookExecution::PreviewViewport { runner, .. }
                | WorkbookExecution::ProjectFormAction { runner, .. } =>
                    runner.may_handle_application_events(),
                _ => false,
            };
        let events = match &execution {
            WorkbookExecution::Event { procedures, .. }
            | WorkbookExecution::CancellableEvent { procedures, .. } => *procedures,
            WorkbookExecution::WorkbookCallback { procedure, .. } => ("", *procedure),
            WorkbookExecution::ConfirmedSheetDelete
            | WorkbookExecution::PivotUpdates(_)
            | WorkbookExecution::GridCalculation { .. }
            | WorkbookExecution::UnloadProject { .. }
            | WorkbookExecution::StandardEntry { .. }
            | WorkbookExecution::Procedure { .. }
            | WorkbookExecution::ProjectFormAction { .. }
            | WorkbookExecution::PreviewViewport { .. }
            | WorkbookExecution::BoundControl { .. } => ("", ""),
        };
        let mut routes = BTreeMap::new();
        let mut change_routes = BTreeMap::new();
        let mut calculate_routes = BTreeMap::new();
        let mut selection_routes = BTreeMap::new();
        let mut activation_routes = BTreeMap::new();
        let mut before_delete_routes = BTreeMap::new();
        let mut pivot_update_routes = BTreeMap::new();
        let mut sheet_route = None;
        for (index, (&id, runtime)) in sheets.iter_mut().enumerate() {
            let route = index as u64 + 1;
            if runtime.has_procedure("Worksheet_Change") {
                change_routes.insert(id, route);
            }
            if runtime.has_procedure("Worksheet_Calculate") {
                calculate_routes.insert(id, route);
            }
            if runtime.has_procedure("Worksheet_PivotTableUpdate") {
                pivot_update_routes.insert(id, route);
            }
            if runtime.has_procedure("Worksheet_SelectionChange") {
                selection_routes.insert(id, route);
            }
            if runtime.has_procedure(BEFORE_DELETE.0) {
                before_delete_routes.insert(id, route);
            }
            for (activated, procedure) in [
                (false, "Worksheet_Deactivate"),
                (true, "Worksheet_Activate"),
            ] {
                if runtime.has_procedure(procedure) {
                    activation_routes.insert((id, activated), route);
                }
            }
            if id == worksheet && runtime.has_procedure(events.0) {
                sheet_route = Some(route);
            }
            routes.insert(route, &mut runtime.session);
        }
        let mut workbook_entry = false;
        let mut workbook_change = false;
        let mut workbook_calculate = false;
        let mut workbook_pivot_update = false;
        let mut workbook_selection = false;
        let mut workbook_activation = [false; 2];
        let mut workbook_new_sheet = false;
        let mut workbook_before_delete = false;
        if let Some(runtime) = workbook {
            workbook_entry = runtime.has_procedure(events.1);
            workbook_new_sheet = runtime.has_procedure("Workbook_NewSheet");
            workbook_before_delete = runtime.has_procedure(BEFORE_DELETE.1);
            workbook_change = runtime.has_procedure("Workbook_SheetChange");
            workbook_calculate = runtime.has_procedure("Workbook_SheetCalculate");
            workbook_pivot_update = runtime.has_procedure("Workbook_SheetPivotTableUpdate");
            workbook_selection = runtime.has_procedure("Workbook_SheetSelectionChange");
            workbook_activation = ["Workbook_SheetDeactivate", "Workbook_SheetActivate"]
                .map(|procedure| runtime.has_procedure(procedure));
            routes.insert(WORKBOOK_EVENT_ROUTE, &mut runtime.session);
        }
        let mut ranges = self.ranges.borrow_mut();
        let selection = ranges
            .selection
            .clone()
            .filter(|selection| document.presentation().slide(selection.worksheet).is_some());
        let active_worksheet = selection.as_ref().map_or(worksheet, |s| s.worksheet);
        let previous_selections = ranges.previous_selections.borrow().clone();
        let reference_constants = match &execution {
            WorkbookExecution::Procedure { runner, .. }
            | WorkbookExecution::PreviewViewport { runner, .. }
            | WorkbookExecution::BoundControl { runner, .. } => runner.reference_constants.clone(),
            _ => self.reference_constants.clone(),
        };
        let mut caller = match &mut execution {
            WorkbookExecution::StandardEntry { caller, .. } => caller.take(),
            _ => None,
        };
        let mut host = WorksheetHost {
            caller: caller.as_mut().map(|context| {
                ranges.addin_callers.bind(&context.lifetime, &mut *context.host)
            }).transpose().map_err(|error| WorkbookMacroError::Runtime(
                RuntimeError::new(i32::from(error.number), None, error.message)
            ))?,
            staged: Document::new(document.presentation().clone()),
            reference_constants,
            book_name: document.file_name().unwrap_or("Book1").into(),
            book_path: document.file_path().map(str::to_owned),
            worksheet: active_worksheet,
            active_worksheet,
            commands: Vec::new(),
            pending_charts: Vec::new(),
            drawing_media_bytes: 0,
            note_changes: BTreeMap::new(),
            edit_range_changes: Default::default(),
            selection,
            sheet_selections: ranges.sheet_selections.clone(),
            last_goto: ranges.last_goto,
            previous_selections,
            scheduled_macros: ranges.scheduled_macros.clone(),
            clipboard: ranges.clipboard.clone(),
            selection_permissions: ranges.selection_permissions.clone(),
            ranges: &mut ranges,
            writes: 0,
            text_bytes: 0,
            range_combination_checks: 0,
            geometry_work: 0,
            pivot_source_cells: 0,
            find_work: MAX_FIND_PATTERN_WORK,
            events_enabled: enabled,
            display_alerts: true,
            saved_override: None,
            me: None,
            form: None,
            observer,
            debugger,
            dialogs,
            pending_events: Vec::new(),
            calculating_project: None,
            project_edits: Vec::new(),
            preceding_spills: BTreeMap::new(),
            iteration_seeds: BTreeMap::new(),
            deferred_calculations: None,
            auto_macro_context: false,
            form_scroll_callbacks: BTreeMap::new(),
            application_cancel: None,
            application_events,
            removed_control_events: Vec::new(),
            change_routes,
            calculate_routes,
            pivot_update_routes,
            selection_routes,
            activation_routes,
            workbook_activation,
            workbook_new_sheet,
            before_delete_routes,
            workbook_before_delete,
            deleting: BTreeSet::new(),
            added_sheets: 0,
            document,
            workbook_change,
            workbook_calculate,
            workbook_pivot_update,
            workbook_selection,
            event_scopes: Vec::new(),
        };
        let mut standards = self.standards.as_ref().map(|state| state.borrow_mut());
        if matches!(execution, WorkbookExecution::ConfirmedSheetDelete) {
            host.delete_worksheet(worksheet, true).map_err(|error| {
                WorkbookMacroError::Runtime(RuntimeError::new(
                    i32::from(error.number),
                    None,
                    error.message,
                ))
            })?;
        }
        if let WorkbookExecution::Event { target, .. }
        | WorkbookExecution::CancellableEvent { target, .. } = &execution
        {
            host.queue_sheet_event(worksheet, sheet_route, workbook_entry, events, target)
                .map_err(|error| {
                    WorkbookMacroError::Runtime(RuntimeError::new(
                        i32::from(error.number),
                        None,
                        error.message,
                    ))
                })?;
        }
        if let WorkbookExecution::PivotUpdates(targets) = &execution {
            for (sheet, name) in targets {
                let target = host.pivot_update_target(*sheet, name)
                    .map_err(|error| WorkbookMacroError::Runtime(RuntimeError::new(
                        i32::from(error.number), None, error.message,
                    )))?;
                host.queue_pivot_update(*sheet, target);
            }
        }
        if let WorkbookExecution::WorkbookCallback { procedure, arguments, .. } = &execution
            && *host.events_enabled
        {
            if workbook_entry {
                host.pending_events.push(HostEvent {
                    route: Some(WORKBOOK_EVENT_ROUTE),
                    context: Some(active_worksheet.0),
                    procedure: (*procedure).into(),
                    arguments: arguments.clone(),
                });
            }
            if application_events && let Some(name) = application_workbook_event(procedure) {
                let arguments = std::iter::once(Value::Object(WORKBOOK_OBJECT))
                    .chain(arguments.iter().cloned()).collect();
                host.pending_events.push(HostEvent {
                    route: None,
                    context: Some(active_worksheet.0),
                    procedure: format!("Application_{name}"),
                    arguments,
                });
            }
        }
        let amend_event = matches!(execution, WorkbookExecution::Event { amend: true, .. }
            | WorkbookExecution::PivotUpdates(_));
        let mut grid_notifications = None;
        let (evaluation, amend) = match execution {
            WorkbookExecution::GridCalculation { edits, calculated } => {
                let Some(state) = standards.as_deref_mut() else {
                    return Err(WorkbookMacroError::Runtime(RuntimeError::new(35, None, "Missing VBA project")));
                };
                grid_notifications = Some(calculated);
                host.deferred_calculations = Some(Vec::new());
                host.project_edits = edits;
                (Session::dispatch_routed_with_project(routes, None, &mut state.sessions, &mut host), true)
            }
            WorkbookExecution::StandardEntry { module, procedure, mut arguments, .. } => {
                host.auto_macro_context = matches!(procedure.to_ascii_lowercase().as_str(),
                    "auto_open" | "auto_close" | "auto_activate" | "auto_deactivate");
                let project = standards.as_deref_mut().ok_or_else(|| {
                    WorkbookMacroError::Runtime(RuntimeError::new(35, None, "Missing VBA project"))
                })?;
                let mut session = project.sessions.remove(&module).ok_or_else(|| {
                    WorkbookMacroError::Runtime(RuntimeError::new(
                        35,
                        None,
                        "Missing scheduled VBA module",
                    ))
                })?;
                routes.insert(MANUAL_MACRO_ROUTE, &mut session);
                let result = Session::dispatch_routed_with_project(
                    routes,
                    Some((MANUAL_MACRO_ROUTE, procedure.as_str(), &mut arguments)),
                    &mut project.sessions,
                    &mut host,
                );
                project.sessions.insert(module, session);
                (result, false)
            }
            WorkbookExecution::ProjectFormAction { runner, instance, action } => {
                host.apply_program_form_action(instance, action).map_err(|error| {
                    WorkbookMacroError::Runtime(RuntimeError::new(i32::from(error.number), None, error.message))
                })?;
                let saved = standards.as_deref_mut().and_then(|state| {
                    let (name, source) = runner.entry_source.as_ref()?;
                    if state.sources.get(name) != Some(source) { return None; }
                    state.sessions.remove(name).map(|session| (name.clone(), session))
                });
                let project = standards.as_deref_mut().map_or(&mut runner.project, |state| &mut state.sessions);
                let result = if let Some((name, mut session)) = saved {
                    routes.insert(MANUAL_MACRO_ROUTE, &mut session);
                    let evaluation = Session::dispatch_routed_with_project(routes, None, project, &mut host);
                    project.insert(name, session);
                    evaluation
                } else {
                    routes.insert(MANUAL_MACRO_ROUTE, &mut runner.session);
                    Session::dispatch_routed_with_project(routes, None, project, &mut host)
                };
                (result, false)
            }
            WorkbookExecution::PreviewViewport { runner, form, action } => {
                host.form = Some(program_forms::Access::Borrowed(form));
                host.apply_viewport_action(action).map_err(|error| {
                    WorkbookMacroError::Runtime(RuntimeError::new(i32::from(error.number), None, error.message))
                })?;
                if let Some(mut event) = host.pending_events.pop() {
                    if runner.has_procedure(&event.procedure) {
                        event.route = Some(MANUAL_MACRO_ROUTE);
                        host.pending_events.push(event);
                    } else {
                        host.finish_form_scroll(&event, true);
                    }
                }
                routes.insert(MANUAL_MACRO_ROUTE, &mut runner.session);
                let project = standards.as_deref_mut().map_or(&mut runner.project, |state| &mut state.sessions);
                (Session::dispatch_routed_with_project(routes, None, project, &mut host), false)
            }
            WorkbookExecution::BoundControl {
                runner,
                form,
                index,
                input,
            } => {
                host.form = Some(program_forms::Access::Borrowed(form));
                let action = input.action();
                let changed = host.set_bound_control(index, input, true).map_err(|error| {
                    WorkbookMacroError::Runtime(RuntimeError::new(
                        i32::from(error.number),
                        None,
                        error.message,
                    ))
                })?;
                if changed {
                    for suffix in (action != Some("Scroll")).then_some("Change").into_iter().chain(action) {
                        let procedure = format!("{}_{suffix}", host.form.as_ref().unwrap().controls[index].name);
                        if runner.has_procedure(&procedure) {
                            host.pending_events.push(HostEvent {
                                procedure, route: Some(MANUAL_MACRO_ROUTE),
                                arguments: Vec::new(), context: None,
                            });
                        }
                    }
                }
                routes.insert(MANUAL_MACRO_ROUTE, &mut runner.session);
                let project = standards
                    .as_deref_mut()
                    .map_or(&mut runner.project, |state| &mut state.sessions);
                (
                    Session::dispatch_routed_with_project(routes, None, project, &mut host),
                    false,
                )
            }
            WorkbookExecution::Event { .. } | WorkbookExecution::ConfirmedSheetDelete
            | WorkbookExecution::PivotUpdates(_) => {
                let mut empty = BTreeMap::new();
                let project = standards
                    .as_deref_mut()
                    .map_or(&mut empty, |state| &mut state.sessions);
                (
                    Session::dispatch_routed_with_project(routes, None, project, &mut host),
                    amend_event,
                )
            }
            WorkbookExecution::UnloadProject { manual_runner } => {
                let mut empty = BTreeMap::new();
                let project = match manual_runner {
                    Some(runner) => {
                        routes.insert(MANUAL_MACRO_ROUTE, &mut runner.session);
                        standards.as_deref_mut().map_or(&mut runner.project, |state| &mut state.sessions)
                    }
                    None => standards.as_deref_mut().map_or(&mut empty, |state| &mut state.sessions),
                };
                (Ok(Session::unload_project(routes, project, &mut host)), false)
            }
            WorkbookExecution::CancellableEvent { cancel, .. } => {
                let mut empty = BTreeMap::new();
                let project = standards
                    .as_deref_mut()
                    .map_or(&mut empty, |state| &mut state.sessions);
                (
                    host.run_cancellable_events(&mut routes, project, cancel),
                    false,
                )
            }
            WorkbookExecution::WorkbookCallback { cancel, .. } => {
                let mut empty = BTreeMap::new();
                let project = standards
                    .as_deref_mut()
                    .map_or(&mut empty, |state| &mut state.sessions);
                let result = if let Some(cancel) = cancel {
                    host.run_cancellable_events(&mut routes, project, cancel)
                } else {
                    Session::dispatch_routed_with_project(routes, None, project, &mut host)
                };
                (result, false)
            }
            WorkbookExecution::Procedure {
                runner,
                procedure,
                form,
                arguments,
            } => {
                host.form = form.map(program_forms::Access::Borrowed);
                let entry = Some((MANUAL_MACRO_ROUTE, procedure, arguments));
                runner.project_trace = None;
                let evaluation = if let Some(state) = standards.as_deref_mut() {
                    let saved = runner.entry_source.as_ref().and_then(|(name, source)| {
                        state.sessions.remove(name).map(|session| {
                            let same_source = state.sources.get(name) == Some(source);
                            (name.clone(), same_source, session)
                        })
                    });
                    let mut saved = saved;
                    let session = match saved.as_mut() {
                        Some((_, true, session)) => {
                            session.set_tracing(runner.tracing);
                            session
                        }
                        _ => &mut runner.session,
                    };
                    routes.insert(MANUAL_MACRO_ROUTE, session);
                    let result = Session::dispatch_routed_with_project(
                        routes,
                        entry,
                        &mut state.sessions,
                        &mut host,
                    );
                    if let Some((name, same_source, mut session)) = saved {
                        if same_source {
                            runner.project_trace = session.take_execution_trace();
                        }
                        state.sessions.insert(name, session);
                    }
                    result
                } else {
                    routes.insert(MANUAL_MACRO_ROUTE, &mut runner.session);
                    Session::dispatch_routed_with_project(
                        routes,
                        entry,
                        &mut runner.project,
                        &mut host,
                    )
                };
                (evaluation, false)
            }
        };
        let evaluation = evaluation.map_err(WorkbookMacroError::Runtime)?;
        if host.debugger.as_deref().is_some_and(ibis_vba::Debugger::stop_requested) {
            return Err(WorkbookMacroError::Runtime(RuntimeError::new(18, None, "User interrupt occurred")));
        }

        if record_output {
            for line in &evaluation.immediate_output {
                append_event_line(&mut host.ranges.event_output, line);
            }
        }
        let notifications = host.deferred_calculations.take();
        host.commit(amend)?;
        if let (Some(calculated), Some(extra)) = (grid_notifications, notifications) {
            for sheet in extra {
                if !calculated.contains(&sheet) {
                    calculated.push(sheet);
                }
            }
        }
        Ok(evaluation)
    }
}

#[derive(Default)]
struct RangeObjects {
    volatile_formulas: BTreeMap<(SlideId, u32, u32), String>,
    file_system_objects: file_system_object::Objects,
    opened_workbooks: open_workbooks::OpenWorkbooks,
    addin_caller_lifetime: Rc<()>,
    addin_callers: addins::CallerRegistry,
    custom_property_handles: document_properties::CustomHandles,
    allow_modeless_forms: bool,
    isolated_addin: bool,
    program_forms: program_forms::Registry,
    debug_edits: Option<Vec<Command>>,
    pictures: BTreeMap<u64, PictureObject>,
    picture_pixels: u64,
    event_output: std::collections::VecDeque<String>,
    skip_legacy_auto_close: bool,
    scheduler_active: bool,
    key_assignments: on_key::KeyAssignments,
    characters: cell_characters::CharacterObjects,
    scheduled_macros: BTreeMap<(i64, String), Option<i64>>,
    number_separators: international::NumberSeparators,
    status_bar: VbaStatusBar,
    save_requests: workbook_save::VbaSaveRequests,
    file_dialogs: file_dialog::FileDialogs,
    environment: application_environment::Environment,
    #[cfg(test)]
    regional_test_profile: Option<(&'static str, bool)>,
    entries: Vec<RangeObject>,
    by_address: BTreeMap<RangeKey, ObjectHandle>,
    total_areas: usize,
    sheets: Vec<SlideId>,
    sheet_handles: BTreeMap<SlideId, ObjectHandle>,
    workbook_source: Option<Arc<ibis_formats::Source>>,
    stdole: std::cell::OnceCell<Result<bool, String>>,
    created_chart: bool,
    workbook_code_name: Option<String>,
    worksheet_code_names: BTreeMap<SlideId, String>,
    names: Vec<NameKey>,
    name_handles: BTreeMap<NameKey, ObjectHandle>,
    charts: Vec<(SlideId, ShapeId)>,
    chart_handles: BTreeMap<(SlideId, ShapeId), ObjectHandle>,
    chart_points: charts::points::Registry,
    notes: range_notes::NoteObjects,
    conditions: format_conditions::ConditionHandles,
    threads: threaded_comments::ThreadObjects,
    edit_ranges: protection::EditRangeObjects,
    tables: list_objects::TableObjects,
    sorts: sort_objects::Objects,
    pivots: pivot_tables::Objects,
    shapes: shapes::Objects,
    last_find: Option<RangeSearch>,
    find_format: find_format::CellFormat,
    replace_format: find_format::CellFormat,
    search_options: SharedSearchOptions,
    replace_match_case: bool,
    selection: Option<WorkbookSelection>,
    sheet_selections: BTreeMap<SlideId, WorkbookSelection>,
    last_goto: Option<ObjectHandle>,
    previous_selections: Rc<RefCell<SelectionHistory>>,
    clipboard: Option<range_clipboard::RangeClipboard>,
    selection_permissions: BTreeMap<SlideId, (bool, bool)>,
    #[cfg(windows)]
    automation: crate::vba_com::Objects,
}

impl RangeObjects {
    fn set_workbook_source(&mut self, source: Option<Arc<ibis_formats::Source>>) {
        if let (Some(old), Some(new)) = (&self.workbook_source, &source)
            && Arc::ptr_eq(old, new)
        {
            return;
        }
        self.stdole.take();
        self.workbook_source = source;
    }

    fn has_stdole(&self) -> Result<bool, HostError> {
        self.stdole.get_or_init(|| {
            self.workbook_source.as_deref().map_or(Ok(true), crate::vba_inspector::workbook_has_stdole)
        }).clone().map_err(|error| HostError::new(48, error))
    }

    fn assign_picture(&self, picture: &mut FormPicture, value: Value) -> Result<(), HostError> {
        let assigned = match &value {
            Value::Object(handle) => Some(*handle),
            _ => None,
        };
        let source = match value {
            Value::Nothing => None,
            Value::Object(handle) => Some(
                self
                    .pictures
                    .get(&handle.0)
                    .ok_or_else(|| HostError::new(13, "Expected a Picture object"))?,
            ),
            _ => return Err(HostError::new(13, "Expected a Picture object")),
        };
        picture.raster = source.and_then(|source| source.raster.clone());
        picture.empty_handle = assigned.filter(|_| picture.raster.is_none());
        picture.metrics = source.map(|source| source.metrics);
        picture.pixel_size = source.map_or((0, 0), |source| source.size);
        picture.tile_block.take();
        Ok(())
    }

    fn register_picture(&mut self, picture: &FormPicture) -> Result<Value, HostError> {
        let Some(metrics) = picture.metrics else {
            return Ok(Value::Nothing);
        };
        let limit = || HostError::new(28, "Picture object limit exceeded");
        const BASE: u64 = 1 << 38;
        let handle = if let Some(raster) = &picture.raster {
            ObjectHandle(
                BASE + u64::try_from(raster.id.0)
                    .ok()
                    .filter(|id| *id < BASE)
                    .ok_or_else(limit)?,
            )
        } else if let Some(handle) = picture.empty_handle {
            return Ok(Value::Object(handle));
        } else {
            ObjectHandle(2 * BASE + self.pictures.len() as u64)
        };
        let count = self.pictures.len();
        if let std::collections::btree_map::Entry::Vacant(entry) = self.pictures.entry(handle.0) {
            let (width, height) = picture.pixel_size;
            let total = self.picture_pixels + u64::from(width) * u64::from(height);
            if total > 16 * 1024 * 1024 || count >= MAX_RANGE_OBJECTS {
                return Err(limit());
            }
            entry.insert(PictureObject {
                raster: picture.raster.clone(),
                size: picture.pixel_size,
                metrics,
            });
            self.picture_pixels = total;
        }
        Ok(Value::Object(handle))
    }

    fn set_selection(&mut self, selection: Option<WorkbookSelection>) {
        let worksheet = selection.as_ref().map(|selection| selection.worksheet);
        if let Some(mut previous) = std::mem::replace(&mut self.selection, selection)
            && Some(previous.worksheet) != worksheet
        {
            previous.goto_scroll = None;
            self.sheet_selections.insert(previous.worksheet, previous);
        }
    }
}

#[derive(Clone, PartialEq, Eq)]
pub(crate) struct WorkbookSelection {
    pub worksheet: SlideId,
    pub row: u32,
    pub column: u32,
    pub areas: Vec<CellRange>,
    pub goto_scroll: Option<bool>,
}

const PREVIOUS_SELECTION_LIMIT: usize = 4;

#[derive(Clone, Default)]
pub(crate) struct SelectionHistory(VecDeque<SelectionOrigin>);

#[derive(Clone)]
enum SelectionOrigin {
    Local(RangeObject),
    // A later session may reuse a numeric handle. Never resolve it to a
    // different snapshot, even if that book has the same name.
    External(ObjectHandle, std::sync::Weak<()>),
}

impl SelectionHistory {
    pub(crate) fn remember(&mut self, selection: WorkbookSelection) {
        self.push(RangeObject {
            worksheet: selection.worksheet,
            areas: selection.areas.into(),
            view: RangeView::Cells,
            areas_parent: None,
        });
    }

    fn push(&mut self, range: RangeObject) {
        self.push_origin(SelectionOrigin::Local(range));
    }

    fn push_origin(&mut self, origin: SelectionOrigin) {
        // Expired snapshots must not evict valid local entries from the
        // four most recent destinations.
        self.0.retain(|entry| !matches!(entry,
            SelectionOrigin::External(_, owner) if owner.strong_count() == 0
        ));
        self.0.push_front(origin);
        self.0.truncate(PREVIOUS_SELECTION_LIMIT);
    }
}

use crate::find::{FindLookIn, RangeSearchOptions, SharedSearchOptions};

#[derive(Clone)]
struct RangeSearch {
    text: String,
    options: RangeSearchOptions,
    case_sensitive: bool,
    format: Option<find_format::CellFormat>,
}

#[derive(Clone, Copy)]
enum CellChangeTargets<'a> {
    Together(&'a [CellRange]),
    Separate(&'a [CellRange]),
}

impl<'a> CellChangeTargets<'a> {
    fn events(self) -> impl Iterator<Item = &'a [CellRange]> {
        let (together, separate) = match self {
            Self::Together(target) => (Some(target), &[][..]),
            Self::Separate(targets) => (None, targets),
        };
        together
            .into_iter()
            .chain(separate.iter().map(std::slice::from_ref))
    }
}

/// RemoveDuplicates notifies Change before Calculate; direct cell writes notify in the opposite order.
pub(crate) fn changes_before_calculation(commands: &[Command]) -> bool {
    matches!(commands, [Command::Sheet(SheetCommand::RemoveDuplicates { .. })])
}



#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
enum RangeView {
    Cells,
    Areas,
    Rows,
    Columns,
}

type RangeKey = (SlideId, RangeView, Option<u64>, Vec<(u32, u32, u32, u32)>);

#[derive(Clone)]
struct RangeObject {
    worksheet: SlideId,
    areas: Arc<[CellRange]>,
    view: RangeView,
    areas_parent: Option<ObjectHandle>,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum RangeSheet {
    Current(SlideId),
    OpenWorkbook { book: ObjectHandle, index: usize },
}

pub(crate) trait DebugDialogs {
    fn input_box(
        &mut self,
        request: ibis_vba::InputBoxRequest,
        select_range: bool,
    ) -> Result<Option<String>, HostError>;

    fn supports_modal_form(&self) -> bool { false }

    fn modal_form_action(
        &mut self, _instance: u64, _form: RuntimeForm,
    ) -> Result<crate::vba_inspector::live_form::ModalFormAction, HostError> {
        Err(HostError::new(5, "VBA UserForm presentation is unavailable"))
    }

    fn message_box(
        &mut self,
        request: ibis_vba::MessageBoxRequest,
    ) -> Result<ibis_vba::MessageBoxResult, HostError>;

    /// The platform's file chooser; `None` when the user cancels.
    fn file_dialog(
        &mut self,
        _request: file_dialog::FileDialogRequest,
    ) -> Result<Option<Vec<std::path::PathBuf>>, HostError> {
        Err(HostError::new(5, "File dialogs are unavailable in this host"))
    }
}

struct WorksheetHost<'a> {
    caller: Option<addins::Caller<'a>>,
    staged: Document,
    reference_constants: ReferenceConstants,
    book_name: String,
    scheduled_macros: BTreeMap<(i64, String), Option<i64>>,
    book_path: Option<String>,
    worksheet: SlideId,
    active_worksheet: SlideId,
    commands: Vec<Command>,
    pending_charts: Vec<charts::PendingChart>,
    drawing_media_bytes: usize,
    note_changes: BTreeMap<range_notes::NoteKey, Option<ObjectHandle>>,
    edit_range_changes: protection::EditRangeChanges,
    selection: Option<WorkbookSelection>,
    sheet_selections: BTreeMap<SlideId, WorkbookSelection>,
    last_goto: Option<ObjectHandle>,
    previous_selections: SelectionHistory,
    clipboard: Option<range_clipboard::RangeClipboard>,
    selection_permissions: BTreeMap<SlideId, (bool, bool)>,
    ranges: &'a mut RangeObjects,
    writes: usize,
    text_bytes: usize,
    range_combination_checks: usize,
    geometry_work: usize,
    pivot_source_cells: u64,
    find_work: usize,
    events_enabled: &'a mut bool,
    display_alerts: bool,
    saved_override: Option<(usize, bool)>,
    me: Option<ObjectHandle>,
    form: Option<program_forms::Access<'a>>,
    debugger: Option<&'a mut (dyn ibis_vba::Debugger + 'static)>,
    observer: Option<&'a mut (dyn ibis_vba::Debugger + 'static)>,
    dialogs: Option<&'a mut (dyn DebugDialogs + 'static)>,
    pending_events: Vec<HostEvent>,
    calculating_project: Option<evaluate::Calculation>,
    project_edits: Vec<(SlideId, u32, u32)>,
    preceding_spills: BTreeMap<(SlideId, u32, u32), CellRange>,
    iteration_seeds: BTreeMap<(SlideId, u32, u32), (String, f64)>,
    deferred_calculations: Option<Vec<SlideId>>,
    auto_macro_context: bool,
    form_scroll_callbacks: BTreeMap<u64, form_viewport::ScrollCallback>,
    application_cancel: Option<bool>,
    application_events: bool,
    removed_control_events: Vec<usize>,
    change_routes: BTreeMap<SlideId, u64>,
    calculate_routes: BTreeMap<SlideId, u64>,
    pivot_update_routes: BTreeMap<SlideId, u64>,
    selection_routes: BTreeMap<SlideId, u64>,
    activation_routes: BTreeMap<(SlideId, bool), u64>,
    workbook_activation: [bool; 2],
    workbook_new_sheet: bool,
    before_delete_routes: BTreeMap<SlideId, u64>,
    workbook_before_delete: bool,
    deleting: BTreeSet<SlideId>,
    added_sheets: usize,
    document: &'a mut Document,
    workbook_change: bool,
    workbook_calculate: bool,
    workbook_pivot_update: bool,
    workbook_selection: bool,
    event_scopes: Vec<(SlideId, Option<ObjectHandle>)>,
}

fn form_point(value: Value, size: bool) -> Result<f64, HostError> {
    let points = match &value {
        Value::Empty => Some(0.),
        Value::Boolean(value) => Some(-f64::from(u8::from(*value))),
        Value::Text(text) => text.trim().parse().ok(),
        Value::Null => return Err(HostError::new(94, "Invalid use of Null")),
        _ => value.worksheet_number(),
    }
    .ok_or_else(|| HostError::new(13, "Expected a numeric form dimension"))?;
    let maximum = f64::from(i32::MAX) * 72. / 2540.;
    if !points.is_finite() || points.abs() > maximum || size && points < 0. {
        return Err(HostError::new(380, "Invalid form dimension"));
    }
    Ok(f64::from(points as f32))
}

impl WorksheetHost<'_> {
    fn load_picture(&mut self, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        if !self.ranges.has_stdole()? {
            return Ok(None);
        }
        if arguments.len() > 4 {
            return Err(HostError::new(450, "Wrong number of arguments"));
        }
        let mut options = [0; 3];
        for (option, value) in options.iter_mut().zip(arguments.iter().skip(1)) {
            *option = range_geometry_argument(Some(value))?.unwrap_or(0);
        }
        let path = match arguments.first() {
            None | Some(Value::Empty | Value::Missing) => "",
            Some(Value::Text(path)) => path.as_str(),
            _ => return Err(HostError::new(13, "Type mismatch")),
        };
        if path.is_empty() {
            return self.ranges.register_picture(&FormPicture::empty_ole()).map(Some);
        }
        use std::io::Read;
        let input = workbook_input::open(self.book_path.as_deref(), path)?;
        const LIMIT: u32 = 8 * 1024 * 1024;
        if input.length > LIMIT {
            return Err(HostError::new(481, "Invalid picture"));
        }
        let mut data = Vec::with_capacity(input.length as usize);
        input
            .reader
            .take(u64::from(LIMIT) + 1)
            .read_to_end(&mut data)
            .map_err(|_| HostError::new(75, "Path/File access error"))?;
        if data.len() > LIMIT as usize {
            return Err(HostError::new(481, "Invalid picture"));
        }
        let mut picture = FormPicture::default();
        let budget = 16 * 1024 * 1024 - self.ranges.picture_pixels;
        let dpi = picture_screen_dpi();
        match image::guess_format(&data).ok() {
            Some(image::ImageFormat::Ico) if options != [0; 3] => {
                picture.decode_icon(&data, budget, dpi, options)
                    .map_err(|number| HostError::new(number, if number == 5 {
                        "Invalid procedure call or argument"
                    } else {
                        "Invalid picture"
                    }))?;
            }
            format if options == [0; 3] || format == Some(image::ImageFormat::Bmp) => {
                picture.decode_data(&data, budget, dpi)
                    .map_err(|_| HostError::new(481, "Invalid picture"))?;
            }
            _ => return Err(HostError::new(445, "Picture options for this format are not supported")),
        }
        self.ranges.register_picture(&picture).map(Some)
    }

    fn document_class(&self, name: &str) -> Option<&'static str> {
        if name.eq_ignore_ascii_case("ThisWorkbook")
            || self.ranges.workbook_code_name.as_ref().is_some_and(|code| code.eq_ignore_ascii_case(name))
        {
            Some("workbook")
        } else if self.ranges.worksheet_code_names.values().any(|code| code.eq_ignore_ascii_case(name)) {
            Some("worksheet")
        } else {
            None
        }
    }

    fn run_cancellable_events(
        &mut self,
        routes: &mut BTreeMap<u64, &mut Session>,
        project: &mut BTreeMap<String, Session>,
        cancel: &mut bool,
    ) -> Result<Evaluation, RuntimeError> {
        let mut immediate_output = Vec::new();
        let mut ended = false;
        for mut event in std::mem::take(&mut self.pending_events) {
            let result = if let Some(route) = event.route {
                if !self.enter_event(&event) {
                    continue;
                }
                let mut args = event.arguments.clone();
                args.push(Value::Boolean(*cancel));
                let sessions = routes.iter_mut().map(|(&route, session)| (route, &mut **session)).collect();
                let result = Session::dispatch_routed_with_project(
                    sessions, Some((route, &event.procedure, &mut args)), project, self,
                );
                self.leave_event(&event);
                *cancel = args.pop() == Some(Value::Boolean(true));
                result
            } else if self.event_connection_point(&event).is_some() {
                self.application_cancel = None;
                event.arguments.push(Value::Boolean(*cancel));
                self.pending_events.push(event);
                let sessions = routes.iter_mut().map(|(&route, session)| (route, &mut **session)).collect();
                let result = Session::dispatch_routed_with_project(sessions, None, project, self);
                if let Some(updated) = self.application_cancel.take() {
                    *cancel = updated;
                }
                result
            } else {
                continue;
            }?;
            immediate_output.extend(result.immediate_output);
            if result.ended {
                ended = true;
                break;
            }
        }
        Ok(Evaluation {
            value: Value::Empty,
            immediate_output,
            ended,
        })
    }

    fn sheet(&self, worksheet: SlideId) -> Result<&Sheet, HostError> {
        ibis_doc_model::sheet_calc::worksheet_by_id(self.staged.presentation(), worksheet)
            .map(std::sync::Arc::as_ref)
            .ok_or_else(|| HostError::new(1004, "Worksheet is unavailable"))
    }

    #[cfg(not(target_family = "wasm"))]
    fn save_workbook_copy(&self, arguments: &[Value]) -> Result<Value, HostError> {
        let [filename] = arguments else {
            return Err(HostError::new(
                if arguments.is_empty() { 449 } else { 450 },
                "Workbook.SaveCopyAs requires one FileName",
            ));
        };
        if matches!(filename, Value::Missing) {
            return Err(HostError::new(449, "Workbook.SaveCopyAs requires FileName"));
        }
        let Value::Text(filename) = filename else {
            return Err(HostError::new(13, "FileName must be a string"));
        };
        if self.debugger.is_some() {
            return Err(HostError::new(70, "Workbook copy debugging does not create output files"));
        }
        let path = self.book_path.as_deref().ok_or_else(|| {
            HostError::new(1004, "Save the open workbook before creating a copy")
        })?;
        let extension = std::path::Path::new(path).extension().and_then(std::ffi::OsStr::to_str)
            .map(str::to_ascii_lowercase);
        if !matches!(extension.as_deref(), Some("xlsx" | "xlsm" | "xlam" | "xltx" | "xltm"))
            || !std::path::Path::new(filename).extension().and_then(std::ffi::OsStr::to_str)
                .is_some_and(|requested| extension.as_ref().is_some_and(|expected| requested.eq_ignore_ascii_case(expected)))
        {
            return Err(HostError::new(1004, "The copy must use the open workbook's OOXML extension"));
        }
        let source = self.ranges.workbook_source.as_ref().ok_or_else(|| {
            HostError::new(1004, "The open workbook has no OOXML source")
        })?;
        let target = workbook_input::prepare_copy_target(Some(path), filename)?;
        let presentation = self.staged.presentation();
        let mut calculated;
        let presentation = if crate::calculate_before_save(presentation) {
            calculated = Document::new(presentation.clone());
            calculated.execute(vec![Command::Sheet(SheetCommand::CalculateNow)])
                .map_err(|error| HostError::new(1004, error.to_string()))?;
            calculated.presentation()
        } else {
            presentation
        };
        let bytes = source.save(presentation, ibis_formats::SaveOptions::default())
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        workbook_input::publish_copy(target, &bytes)?;
        Ok(Value::Empty)
    }

    fn commit(mut self, amend: bool) -> Result<(), WorkbookMacroError> {
        let saved_override = self.saved_at_last_edit();
        if !self.commands.is_empty() {
            let commands = std::mem::take(&mut self.commands);
            let captured = self.ranges.debug_edits.as_ref().map(|_| commands.clone());
            let result = if amend {
                self.document.amend_last(commands)
            } else {
                self.document.execute(commands)
            };
            result.map_err(|error| WorkbookMacroError::Commit(error.to_string()))?;
            if let (Some(edits), Some(captured)) = (&mut self.ranges.debug_edits, captured) {
                edits.extend(captured);
            }
        }
        if let Some(form) = self.form.as_deref_mut() {
            form.refresh_control_sources(self.document.presentation());
        }
        self.ranges.created_chart = false;
        for chart in &mut self.pending_charts {
            self.ranges.created_chart |= chart.retain_if_present(self.staged.presentation());
        }
        self.ranges.clipboard = self.committed_clipboard();
        self.ranges.scheduled_macros = self.scheduled_macros;
        self.ranges.selection = self.selection;
        self.ranges.sheet_selections = self.sheet_selections;
        self.ranges.last_goto = self.last_goto;
        *self.ranges.previous_selections.borrow_mut() = self.previous_selections;
        self.ranges.selection_permissions = self.selection_permissions;
        self.ranges.notes.commit(self.note_changes);
        self.ranges.edit_ranges.commit(self.edit_range_changes);
        if let Some(saved) = saved_override {
            if saved {
                self.document.mark_clean();
            } else {
                self.document.mark_dirty();
            }
        }
        Ok(())
    }

    fn saved_at_last_edit(&self) -> Option<bool> {
        self.saved_override
            .filter(|&(edits, _)| edits == self.commands.len())
            .map(|(_, saved)| saved)
    }

    fn form_font_owner(&self, object: ObjectHandle) -> Option<form_fonts::Owner> {
        form_fonts::Owner::find(self.form.as_ref()?, object)
    }

    fn form_control_index(&self, object: ObjectHandle) -> Option<usize> {
        let index = usize::try_from(object.0.checked_sub(CONTROL_HANDLE_MASK)?).ok()?;
        (self.form.as_ref()?.contains_control(index) || self.removed_control_events.contains(&index))
            .then_some(index)
    }

    fn control_collection_parent(&self, object: ObjectHandle) -> Option<Option<usize>> {
        let form = self.form.as_ref()?;
        let number = usize::try_from(object.0.checked_sub(CONTROLS_HANDLE_MASK)?).ok()?;
        match number.checked_sub(1) {
            None => Some(None),
            Some(index)
                if form.contains_control(index)
                    && matches!(
                        form.controls.get(index)?.kind,
                        ControlKind::Frame | ControlKind::Page
                    ) =>
            {
                Some(Some(index))
            }
            _ => None,
        }
    }

    fn form_container_value(form: &RuntimeForm, owner: Option<usize>) -> Result<Value, HostError> {
        let Some(owner) = owner else {
            return Ok(Value::Object(FORM_OBJECT));
        };
        let control = form.controls.get(owner)
            .ok_or_else(|| HostError::new(9, "The containing UserForm control is unavailable"))?;
        if control.kind == ControlKind::Page {
            return tab_strip::page_value(form, owner)
                .ok_or_else(|| HostError::new(9, "The containing UserForm Page is unavailable"));
        }
        Ok(Value::Object(ObjectHandle(CONTROL_HANDLE_MASK | owner as u64)))
    }

    fn child_control(
        &self,
        form: &RuntimeForm,
        parent: Option<usize>,
        argument: &Value,
    ) -> Result<Option<Value>, HostError> {
        let index = Self::child_control_index(form, parent, argument)?;
        Ok(Some(Value::Object(ObjectHandle(
            CONTROL_HANDLE_MASK | index as u64,
        ))))
    }

    fn child_control_index(
        form: &RuntimeForm,
        parent: Option<usize>,
        argument: &Value,
    ) -> Result<usize, HostError> {
        let children = form.child_controls(parent);
        match argument {
            Value::Text(name) => children
                .filter(|(_, control)| control.name.eq_ignore_ascii_case(name))
                .map(|(index, _)| index)
                .next(),
            value => {
                let position = match value {
                    Value::Byte(index) => i64::from(*index),
                    Value::Integer(index) => i64::from(*index),
                    Value::Long(index) => i64::from(*index),
                    Value::LongLong(index) => *index,
                    _ => {
                        return Err(HostError::new(
                            13,
                            "UserForm control index must be a name or integer",
                        ));
                    }
                };
                usize::try_from(position)
                    .ok()
                    .and_then(|position| children.map(|(index, _)| index).nth(position))
            }
        }
        .ok_or_else(|| HostError::new(9, "UserForm control not found"))
    }

    fn form_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if object == FORM_OBJECT && name == "hide" {
            if !arguments.is_empty() {
                return Err(HostError::new(450, "UserForm.Hide takes no arguments"));
            }
            if let Some(form) = self.form.as_deref_mut() {
                form.visibility.hide_requested = true;
                return Ok(Some(Value::Empty));
            }
        }
        let parent = self.form_control_index(object);
        let attached = parent.filter(|&index| self.form.as_ref().unwrap().contains_control(index));
        if name == "scroll"
            && let Some(form) = self.form.as_deref_mut()
            && let Some(container) = form.form_container(object, parent)
            && (container.is_some() || !arguments.is_empty()
                || !form.controls.iter().enumerate().any(|(index, control)| {
                    control.name.eq_ignore_ascii_case(name) && form.contains_control(index)
                }))
        {
            self.queue_form_scroll(container, arguments)?;
            return Ok(Some(Value::Empty));
        }
        if name == "setfocus"
            && let Some(index) = attached
            && let Some(form) = self.form.as_deref_mut()
            && form.controls[index].kind.can_take_focus()
        {
            if !arguments.is_empty() {
                return Err(HostError::new(450, "SetFocus takes no arguments"));
            }
            if !form.request_control_focus(index) {
                return Err(HostError::new(
                    5,
                    "Cannot focus an unavailable UserForm control",
                ));
            }
            form.focus.requested_selection = Some(FormFocusSelection::End);
            return Ok(Some(Value::Empty));
        }
        if name == "move" {
            if let Some(index) = attached {
                return self.move_form_control(index, arguments).map(Some);
            }
            if let Some(container) = self.control_collection_parent(object) {
                return self.move_form_controls(container, arguments).map(Some);
            }
        }
        if let Some(container) = self.control_collection_parent(object) {
            match name {
                "add" => return self.add_form_control(container, arguments).map(Some),
                "remove" => return self.remove_form_control(container, arguments).map(Some),
                "clear" => return self.clear_form_controls(container, arguments).map(Some),
                _ => {}
            }
        }
        if let Some(index) = attached
            && self.form.as_ref().unwrap().controls[index].tabs.is_some()
            && matches!(name, "add" | "remove" | "clear")
        {
            return self.edit_tabs(index, name, arguments).map(Some);
        }
        if let Some(index) = attached
            && let Some(tabs) = &self.form.as_ref().unwrap().controls[index].tabs
            && let Some(value) = tabs.strip_member(
                index,
                self.form.as_ref().unwrap().controls[index].kind == ControlKind::MultiPage,
                name,
                arguments,
            )?
        {
            return Ok(Some(value));
        }
        if let Some(index) = attached
            && let Some(list) = self
                .form
                .as_deref_mut()
                .and_then(|form| form.controls.get_mut(index))
                .filter(|control| {
                    !matches!(name, "selected" | "multiselect") || control.kind == ControlKind::ListBox
                })
                .and_then(|control| control.list.as_mut())
        {
            if matches!(name, "list" | "column" | "listcount" | "selected" | "listindex" | "text" | "value") {
                form_binding::refresh_rows(self.staged.presentation(), list)?;
            }
            if let Some((value, changed)) = list.call(name, arguments)? {
                if changed {
                    self.queue_form_change(index);
                }
                return Ok(Some(value));
            }
        }
        let Some(form) = &self.form else {
            return Ok(None);
        };
        if name == "activecontrol"
            && (object == FORM_OBJECT
                || attached.is_some_and(|index| {
                    matches!(
                        form.controls[index].kind,
                        ControlKind::Frame | ControlKind::Page
                    )
                }))
        {
            if !arguments.is_empty() {
                return Err(HostError::new(450, "ActiveControl takes no arguments"));
            }
            return Ok(Some(
                form.active_control(attached)
                    .map_or(Value::Nothing, |index| {
                        Value::Object(ObjectHandle(CONTROL_HANDLE_MASK | index as u64))
                    }),
            ));
        }
        if let Some(parent) = self.control_collection_parent(object) {
            return match (name, arguments) {
                ("count", []) => Ok(Some(Value::Long(form.child_controls(parent).count() as i32))),
                ("item", [argument]) => self.child_control(form, parent, argument),
                ("parent", []) => Self::form_container_value(form, parent).map(Some),
                ("count" | "item" | "parent", _) => {
                    Err(HostError::new(450, "Invalid Controls member arguments"))
                }
                _ => Ok(None),
            };
        }
        if name == "controls"
            && (object == FORM_OBJECT
                || parent.is_some_and(|index| {
                    matches!(
                        form.controls[index].kind,
                        ControlKind::Frame | ControlKind::Page
                    )
                }))
        {
            return match arguments {
                [] => Ok(Some(Value::Object(ObjectHandle(
                    CONTROLS_HANDLE_MASK | parent.map_or(0, |index| index as u64 + 1),
                )))),
                [argument] => self.child_control(form, parent, argument),
                _ => Err(HostError::new(450, "Controls.Item takes one index")),
            };
        }
        if !arguments.is_empty() {
            return Err(HostError::new(450, "UserForm properties take no arguments"));
        }
        if let Some(property) = form_viewport::ScrollProperty::named(name)
            && let Some(container) = form.form_container(object, parent)
        {
            return Ok(Some(form.viewport(container).get(property, form.viewport_size(container))));
        }
        if name == "cycle" && let Some(container) = form.form_container(object, parent) {
            let value = if form.visibility.tab_cycles.contains(&container) { 2 } else { 0 };
            return Ok(Some(Value::Long(value)));
        }
        if object == FORM_OBJECT {
            match name {
                "picture" => return self.ranges.register_picture(&form.visibility.background).map(Some),
                "picturesizemode" => return Ok(Some(Value::Integer(form.visibility.background.size_mode.into()))),
                "picturealignment" => return Ok(Some(Value::Integer(form.visibility.background.alignment.into()))),
                "picturetiling" => return Ok(Some(Value::Boolean(form.visibility.background.tiled))),
                "visible" => return Ok(Some(Value::Boolean(form.visibility.visible()))),
                "showmodal" => return Ok(Some(Value::Boolean(!form.visibility.modeless_by_default))),
                "font" => return Ok(Some(form_fonts::root())),
                "tag" => return Ok(Some(Value::Text(form.tag.clone()))),
                "caption" => return Ok(Some(Value::Text(form.caption.clone()))),
                "name" => return Ok(Some(Value::Text(form.name.clone()))),
                "width" => return Ok(Some(Value::Single(form.width as f32))),
                "height" => return Ok(Some(Value::Single(form.height as f32))),
                _ => {}
            }
            let index = form
                .controls
                .iter()
                .enumerate()
                .find_map(|(index, control)| {
                    (control.kind != ControlKind::Page
                        && control.name.eq_ignore_ascii_case(name)
                        && form.contains_control(index))
                    .then_some(index)
                });
            return Ok(
                index.map(|index| Value::Object(ObjectHandle(CONTROL_HANDLE_MASK | index as u64)))
            );
        }
        let Some(index) = parent else {
            return Ok(None);
        };
        let Some(control) = form.controls.get(index) else {
            return Ok(None);
        };
        if name == "parent" {
            return Self::form_container_value(form, control.parent).map(Some);
        }
        if control.kind == ControlKind::RefEdit && name == "controlsource"
            && control.state == FormControlState::Added
        {
            // A dynamically added RefEdit exposes the setter but no getter.
            return Err(HostError::new(-2147352573, "Member not found"));
        }
        if control.kind.accepts_control_source() && name == "controlsource" {
            return Ok(Some(Value::Text(
                control
                    .editing
                    .source
                    .as_ref()
                    .map_or_else(String::new, |source| source.address.clone()),
            )));
        }
        if matches!(name, "value" | "text" | "textlength")
            && let Some((worksheet, row, column)) = control
                .editing
                .source
                .as_ref()
                .and_then(|source| source.cell)
        {
            let mut text = ControlSource::bound_value(control, self.sheet(worksheet)?, row, column);
            if control.editing.refedit_baseline.as_ref() == Some(&text) {
                text.clone_from(&control.value);
            }
            if matches!(control.kind, ControlKind::Numeric(_)) {
                return Ok((name == "value").then(|| Value::Long(text.parse().expect("numeric binding"))));
            }
            if !control.kind.has_text_value() {
                return Ok((name == "value").then(|| match text.as_str() {
                    "0" => Value::Boolean(false),
                    "1" => Value::Boolean(true),
                    _ => Value::Null,
                }));
            }
            return Ok(Some(if name == "textlength" {
                Value::Long(text.encode_utf16().count() as i32)
            } else {
                Value::Text(text)
            }));
        }
        Ok(match name {
            "font" if form_fonts::supports_font(control.kind) => Some(form_fonts::value(index)),
            "tabindex" if control.kind != ControlKind::Page => {
                Some(Value::Integer(control.tab_index))
            }
            "tabstop" if control.kind != ControlKind::Page => {
                Some(Value::Boolean(control.tab_stop))
            }
            "pictureposition" if control.kind.has_caption_accelerator() => {
                Some(Value::Long(i32::from(control.editing.picture_position.unwrap_or(7))))
            }
            "picture" if control.kind.has_caption_accelerator() => {
                Some(match control.editing.caption_picture.as_deref() {
                    Some(picture) => self.ranges.register_picture(picture)?,
                    None => Value::Nothing,
                })
            }
            "picture" if let Some(picture) = &control.picture => {
                Some(self.ranges.register_picture(picture)?)
            }
            "picturesizemode" if let Some(picture) = &control.picture => {
                Some(Value::Integer(i16::from(picture.size_mode)))
            }
            "picturealignment" if let Some(picture) = &control.picture => {
                Some(Value::Integer(i16::from(picture.alignment)))
            }
            "autosize" if let Some(picture) = &control.picture => {
                Some(Value::Boolean(picture.auto_size))
            }
            "picturetiling" if let Some(picture) = &control.picture => {
                Some(Value::Boolean(picture.tiled))
            }
            "backcolor" if let Some(picture) = &control.picture => {
                Some(Value::Long(picture.back_color as i32))
            }
            "bordercolor" if let Some(picture) = &control.picture => {
                Some(Value::Long(picture.border_color as i32))
            }
            "backstyle" if let Some(picture) = &control.picture => {
                Some(Value::Long(i32::from(picture.opaque)))
            }
            "borderstyle" if let Some(picture) = &control.picture => {
                Some(Value::Long(i32::from(picture.bordered)))
            }
            "specialeffect" if let Some(picture) = &control.picture => {
                Some(Value::Long(i32::from(picture.special_effect)))
            }
            "multiline" if control.kind == ControlKind::TextBox => {
                return Ok(Some(Value::Boolean(control.editing.multiline)));
            }
            "enterkeybehavior" if control.kind == ControlKind::TextBox => {
                return Ok(Some(Value::Boolean(control.editing.enter_key_behavior)));
            }
            "enterfieldbehavior" if matches!(control.kind, ControlKind::TextBox | ControlKind::ComboBox { .. }) => {
                Some(Value::Long(i32::from(control.editing.recall_selection)))
            }
            "passwordchar" if control.kind == ControlKind::TextBox => {
                let unit = control.editing.password_char;
                Some(if unit == 0 { Value::Text(String::new()) } else { Value::from_utf16(vec![unit]) })
            }
            "tabkeybehavior" if control.kind == ControlKind::TextBox => {
                return Ok(Some(Value::Boolean(control.editing.tab_key_behavior)));
            }
            "textalign" if FormTextAlign::for_control(control.kind) => {
                return Ok(Some(Value::Long(control.editing.text_align as i32)));
            }
            "wordwrap" if matches!(control.kind, ControlKind::Label | ControlKind::Button(_) | ControlKind::TextBox) => {
                Some(Value::Boolean(control.editing.caption_wrap.unwrap_or(!matches!(control.kind, ControlKind::Button(_)))))
            }
            "caption" if control.kind.exposes_caption() => {
                Some(Value::Text(control.caption.clone()))
            }
            "value" | "text" if control.kind.has_text_value() => {
                Some(Value::Text(control.value.clone()))
            }
            "locked" if control.kind.supports_locked() => {
                Some(Value::Boolean(control.editing.locked))
            }
            "maxlength" if control.kind.has_text_settings() => {
                Some(Value::Long(control.editing.max_length))
            }
            "autotab" if matches!(control.kind, ControlKind::TextBox | ControlKind::ComboBox { .. }) => {
                Some(Value::Boolean(control.editing.auto_tab))
            }
            "textlength" if control.kind.has_text_settings() => {
                let text = control.list.as_ref().map_or(
                    std::borrow::Cow::Borrowed(control.value.as_str()),
                    ListBox::text,
                );
                Some(Value::Long(text.encode_utf16().count() as i32))
            }
            "matchrequired" if matches!(control.kind, ControlKind::ComboBox { .. }) => {
                Some(Value::Boolean(control.editing.match_required))
            }
            "matchfound" if matches!(control.kind, ControlKind::ComboBox { .. }) => {
                Some(Value::Boolean(
                    control
                        .list
                        .as_ref()
                        .is_some_and(ListBox::has_matching_text),
                ))
            }
            "style" if let ControlKind::ComboBox { editable } = control.kind => {
                Some(Value::Long(if editable { 0 } else { 2 }))
            }
            "value" if control.kind.toggles() => {
                Some(control.selected().map_or(Value::Null, Value::Boolean))
            }
            "triplestate" if control.kind.toggles() => Some(Value::Boolean(control.triple_state)),
            "value" if let Some(tabs) = &control.tabs => Some(Value::Long(tabs.selected)),
            "groupname" if control.kind == ControlKind::OptionButton => {
                Some(Value::Text(control.group.clone()))
            }
            "default" | "cancel" if let ControlKind::Button(keys) = control.kind => {
                Some(Value::Boolean(if name == "default" {
                    keys.default
                } else {
                    keys.cancel
                }))
            }
            "takefocusonclick" if let ControlKind::Button(keys) = control.kind => {
                Some(Value::Boolean(!keys.keep_focus_on_click))
            }
            "accelerator" if control.kind.has_caption_accelerator() => {
                let units = if control.editing.accelerator == 0 {
                    Vec::new()
                } else {
                    vec![control.editing.accelerator]
                };
                Some(Value::from_utf16(units))
            }
            "name" => Some(Value::Text(control.name.clone())),
            "tag" => Some(Value::Text(control.tag.clone())),
            "controltiptext" => Some(Value::Text(control.tooltip.clone())),
            "left" => Some(Value::Single(control.left as f32)),
            "top" => Some(Value::Single(control.top as f32)),
            "width" => Some(Value::Single(control.width as f32)),
            "height" => Some(Value::Single(control.height as f32)),
            "enabled" => Some(Value::Boolean(control.enabled)),
            "visible" => Some(Value::Boolean(control.visible)),
            name if let ControlKind::Numeric(settings) = control.kind => match name {
                "value" => Some(control.numeric_value()),
                "min" => Some(settings.min),
                "max" => Some(settings.max),
                "smallchange" => Some(settings.small_change),
                "largechange" => settings.large_change,
                "orientation" => Some(settings.orientation),
                "delay" => Some(settings.delay),
                _ => None,
            }
            .map(Value::Long),
            _ => None,
        })
    }

    fn set_form_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        let index = self.form_control_index(object);
        if index.is_some_and(|index| !self.form.as_ref().unwrap().contains_control(index)) {
            return Err(HostError::new(438, "A removed UserForm control is read-only"));
        }
        if name == "activecontrol"
            && (object == FORM_OBJECT
                || index.is_some_and(|index| {
                    matches!(
                        self.form.as_ref().unwrap().controls[index].kind,
                        ControlKind::Frame | ControlKind::Page
                    )
                }))
        {
            return Err(HostError::new(383, "ActiveControl is read-only"));
        }
        if let Some(index) = index
            && let Some(list) = self
                .form
                .as_deref_mut()
                .and_then(|form| form.controls.get_mut(index))
                .filter(|control| {
                    !matches!(name, "selected" | "multiselect") || control.kind == ControlKind::ListBox
                })
                .and_then(|control| control.list.as_mut())
        {
            if matches!(name, "list" | "column" | "listcount" | "selected" | "listindex" | "text" | "value") {
                form_binding::refresh_rows(self.staged.presentation(), list)?;
            }
            if let Some(changed) = list.set(name, arguments, &value)? {
                if changed {
                    self.queue_form_change(index);
                }
                return Ok(());
            }
        }
        if !arguments.is_empty() {
            return Err(HostError::new(450, "UserForm properties take no arguments"));
        }
        if name == "name"
            && let Some(index) = index
        {
            return self.rename_form_control(index, value);
        }
        if name == "rowsource"
            && let Some(index) = index
            && let Some(list) = self
                .form
                .as_deref_mut()
                .and_then(|form| form.controls.get_mut(index))
                .and_then(|control| control.list.as_mut())
        {
            let address = form_binding::source_address(value, "RowSource")?;
            if form_binding::populate_rows(
                self.staged.presentation(),
                self.active_worksheet,
                &address,
                list,
            )? {
                self.queue_form_change(index);
            }
            return Ok(());
        }
        if name == "controlsource"
            && let Some(index) = index
            && self
                .form
                .as_ref()
                .is_some_and(|form| form.controls[index].kind.accepts_control_source())
        {
            let address = form_binding::source_address(value, "ControlSource")?;
            if self.set_control_source(index, address)? {
                self.queue_form_change(index);
            }
            return Ok(());
        }
        if let Some(index) = index
            && matches!(name, "text" | "value")
            && let Some(control) = self
                .form
                .as_deref()
                .and_then(|form| form.controls.get(index))
            && control.editing.source.is_some()
        {
            let input = match (control.kind, name, value) {
                (ControlKind::TextBox | ControlKind::RefEdit, _, Value::Text(text)) => BoundFormInput::Text(text),
                (ControlKind::TextBox | ControlKind::RefEdit, _, Value::Empty | Value::Null) => BoundFormInput::Text(String::new()),
                (ControlKind::TextBox | ControlKind::RefEdit, _, _) => return Err(HostError::new(13, "Expected text for a bound text control")),
                (ControlKind::Numeric(settings), "value", value) => {
                    let number = numeric_control_number(value)?;
                    if !settings.bounds().contains(&number) {
                        return Err(HostError::new(380, "Invalid numeric control property value"));
                    }
                    BoundFormInput::Numeric(number, None)
                }
                (_, "value", value) => BoundFormInput::Toggle(boolean_control_value(value)?),
                _ => return Err(HostError::new(438, "The bound control does not expose Text")),
            };
            if self.set_bound_control(index, input, false)? {
                self.queue_form_change(index);
            }
            return Ok(());
        }
        let form = self
            .form
            .as_deref_mut()
            .ok_or_else(|| HostError::new(91, "UserForm is unavailable"))?;
        if object == FORM_OBJECT {
            let background = &mut form.visibility.background;
            match name {
                "picture" => return self.ranges.assign_picture(background, value),
                "picturesizemode" | "picturealignment" => return background.set_display(name, value),
                "picturetiling" => {
                    background.tiled = address_flag(Some(&value), false)?;
                    return Ok(());
                }
                _ => {}
            }
        }
        if object == FORM_OBJECT && name == "showmodal" {
            return Err(HostError::new(383, "UserForm.ShowModal is read-only at run time"));
        }
        if object == FORM_OBJECT && matches!(name, "caption" | "tag") {
            if let Value::Text(caption) = value {
                if name == "tag" {
                    form.tag = caption;
                } else {
                    form.caption = caption;
                }
                return Ok(());
            }
            return Err(HostError::new(13, "UserForm property requires text"));
        }
        if let Some(property) = form_viewport::ScrollProperty::named(name)
            && let Some(container) = form.form_container(object, index)
        {
            let size = form.viewport_size(container);
            let mut viewport = form.viewport(container);
            if let Some(axis) = property.axis() {
                let mut delta = [0.; 2];
                delta[axis] = form_point(value, false)? - viewport.offset(size)[axis];
                let mut actions = [0; 2];
                actions[axis] = 8;
                return self.queue_viewport_motion(container, actions, delta, 1 << axis);
            }
            viewport.set(property, value, size)?;
            form.visibility.viewports.insert(container, viewport);
            return Ok(());
        }
        if name == "cycle" && let Some(container) = form.form_container(object, index) {
            match form_point(value, false)?.ceil() {
                0.0 => { form.visibility.tab_cycles.remove(&container); }
                2.0 => { form.visibility.tab_cycles.insert(container); }
                _ => return Err(HostError::new(380, "Invalid Cycle value")),
            }
            return Ok(());
        }
        if object == FORM_OBJECT && matches!(name, "width" | "height") {
            let dimension = form_point(value, true)?;
            if name == "width" {
                form.width = dimension;
            } else {
                form.height = dimension;
            }
            return Ok(());
        }
        if let Some(index) = index
            && name == "takefocusonclick"
            && let ControlKind::Button(keys) = &mut form.controls[index].kind
        {
            keys.keep_focus_on_click = !address_flag(Some(&value), false)?;
            return Ok(());
        }
        if let Some(index) = index
            && matches!(name, "default" | "cancel")
            && matches!(form.controls[index].kind, ControlKind::Button(_))
        {
            let enabled = address_flag(Some(&value), false)?;
            for (other, control) in form.controls.iter_mut().enumerate() {
                if let ControlKind::Button(keys) = &mut control.kind {
                    let role = if name == "default" {
                        &mut keys.default
                    } else {
                        &mut keys.cancel
                    };
                    if other == index {
                        *role = enabled;
                    } else if enabled {
                        *role = false;
                    }
                }
            }
            return Ok(());
        }
        if let Some(index) = index
            && let Some(control) = form.controls.get_mut(index)
        {
            if name == "tabindex" && control.kind != ControlKind::Page {
                let requested = range_geometry_argument(Some(&value))?
                    .and_then(|index| i16::try_from(index).ok())
                    .filter(|index| *index >= 0)
                    .ok_or_else(|| HostError::new(380, "Invalid TabIndex"))?;
                form.set_tab_index(index, requested as usize);
                return Ok(());
            }
            let changed = match (name, value) {
                ("accelerator", value) if control.kind.has_caption_accelerator() => {
                    control.editing.accelerator = match value {
                        Value::Text(text) => text.encode_utf16().next().unwrap_or(0),
                        Value::Utf16(units) => units.first().copied().unwrap_or(0),
                        _ => return Err(HostError::new(13, "Accelerator requires a string")),
                    };
                    Vec::new()
                }
                ("tabstop", value) if control.kind != ControlKind::Page => {
                    control.tab_stop = address_flag(Some(&value), false)?;
                    Vec::new()
                }
                ("pictureposition", value) if control.kind.has_caption_accelerator() => {
                    let Some(position @ 0..=12) = range_geometry_argument(Some(&value))? else {
                        return Err(HostError::new(380, "Invalid PicturePosition"));
                    };
                    control.editing.picture_position = Some(position as u8);
                    Vec::new()
                }
                ("picture", value) if control.kind.has_caption_accelerator() || control.picture.is_some() => {
                    let picture = if control.kind.has_caption_accelerator() {
                        control.editing.caption_picture.get_or_insert_with(Default::default).as_mut()
                    } else {
                        control.picture.as_mut().expect("checked Image control")
                    };
                    self.ranges.assign_picture(picture, value)?;
                    if picture.auto_size && picture.metrics.is_some() {
                        (control.width, control.height) = picture.natural_size();
                    }
                    Vec::new()
                }
                ("picturesizemode" | "picturealignment", value)
                    if let Some(picture) = control.picture.as_mut() =>
                {
                    picture.set_display(name, value)?;
                    Vec::new()
                }
                ("autosize", value) if let Some(picture) = control.picture.as_mut() => {
                    picture.auto_size = address_flag(Some(&value), false)?;
                    if picture.auto_size && picture.raster.is_some() {
                        (control.width, control.height) = picture.natural_size();
                    }
                    Vec::new()
                }
                ("picturetiling", value) if let Some(picture) = control.picture.as_mut() => {
                    picture.tiled = address_flag(Some(&value), false)?;
                    Vec::new()
                }
                ("backcolor" | "bordercolor", value)
                    if let Some(picture) = control.picture.as_mut() =>
                {
                    let color = range_geometry_argument(Some(&value))?
                        .and_then(|color| i32::try_from(color).ok())
                        .map(|color| color as u32)
                        .filter(|color| form_color_rgb(*color).is_some())
                        .ok_or_else(|| HostError::new(380, "Invalid Image color"))?;
                    if name == "backcolor" {
                        picture.back_color = color;
                    } else {
                        picture.border_color = color;
                    }
                    Vec::new()
                }
                ("backstyle" | "borderstyle", value)
                    if let Some(picture) = control.picture.as_mut() =>
                {
                    let Some(style @ (0 | 1)) = range_geometry_argument(Some(&value))? else {
                        return Err(HostError::new(380, "Invalid Image style"));
                    };
                    if name == "backstyle" {
                        picture.opaque = style == 1;
                    } else {
                        picture.bordered = style == 1;
                        if picture.bordered {
                            picture.special_effect = 0;
                        }
                    }
                    Vec::new()
                }
                ("specialeffect", value) if let Some(picture) = control.picture.as_mut() => {
                    let Some(effect @ (0 | 1 | 2 | 3 | 6)) = range_geometry_argument(Some(&value))?
                    else {
                        return Err(HostError::new(380, "Invalid Image SpecialEffect"));
                    };
                    picture.special_effect = effect as u8;
                    if effect != 0 {
                        picture.bordered = false;
                    }
                    Vec::new()
                }
                (
                    "taborientation" | "style" | "multirow" | "tabfixedwidth" | "tabfixedheight",
                    value,
                ) if let Some(tabs) = control.tabs.as_mut() => {
                    tabs.set_layout(name, value)?;
                    Vec::new()
                }
                ("locked", value) if control.kind.supports_locked() => {
                    control.editing.locked = address_flag(Some(&value), false)?;
                    Vec::new()
                }
                ("matchrequired", value)
                    if matches!(control.kind, ControlKind::ComboBox { .. }) =>
                {
                    control.editing.match_required = address_flag(Some(&value), false)?;
                    Vec::new()
                }
                ("maxlength", value) if control.kind.has_text_settings() => {
                    control.editing.max_length = range_geometry_argument(Some(&value))?
                        .and_then(|length| i32::try_from(length).ok())
                        .filter(|&length| length >= 0)
                        .ok_or_else(|| HostError::new(380, "Invalid MaxLength"))?;
                    Vec::new()
                }
                ("autotab", value) if matches!(control.kind, ControlKind::TextBox | ControlKind::ComboBox { .. }) => {
                    control.editing.auto_tab = address_flag(Some(&value), false)?;
                    Vec::new()
                }
                ("tag", Value::Text(value)) => {
                    control.tag = value;
                    Vec::new()
                }
                ("controltiptext", Value::Text(value)) => {
                    control.tooltip = value;
                    Vec::new()
                }
                ("left" | "top" | "width" | "height", value) => {
                    let dimension = form_point(value, matches!(name, "width" | "height"))?;
                    *match name {
                        "left" => &mut control.left,
                        "top" => &mut control.top,
                        "width" => &mut control.width,
                        _ => &mut control.height,
                    } = dimension;
                    Vec::new()
                }
                ("tag" | "controltiptext", _) => {
                    return Err(HostError::new(13, "Control property requires text"));
                }
                ("multiline", value) if control.kind == ControlKind::TextBox => {
                    control.editing.multiline = address_flag(Some(&value), false)?;
                    Vec::new()
                }
                ("enterkeybehavior", value) if control.kind == ControlKind::TextBox => {
                    control.editing.enter_key_behavior = address_flag(Some(&value), false)?;
                    Vec::new()
                }
                ("enterfieldbehavior", value) if matches!(control.kind, ControlKind::TextBox | ControlKind::ComboBox { .. }) => {
                    control.editing.recall_selection = match range_geometry_argument(Some(&value))? {
                        Some(0) => false,
                        Some(1) => true,
                        _ => return Err(HostError::new(380, "Invalid EnterFieldBehavior")),
                    };
                    Vec::new()
                }
                ("passwordchar", value) if control.kind == ControlKind::TextBox => {
                    let units = match value {
                        Value::Text(text) => text.encode_utf16().collect::<Vec<_>>(),
                        Value::Utf16(units) => units,
                        Value::Null => return Err(HostError::new(94, "Invalid use of Null")),
                        _ => return Err(HostError::new(13, "PasswordChar requires a string")),
                    };
                    control.editing.password_char = match units.as_slice() {
                        [] => 0,
                        [unit] => *unit,
                        _ => return Err(HostError::new(380, "PasswordChar requires one UTF-16 code unit")),
                    };
                    Vec::new()
                }
                ("tabkeybehavior", value) if control.kind == ControlKind::TextBox => {
                    control.editing.tab_key_behavior = address_flag(Some(&value), false)?;
                    Vec::new()
                }
                ("textalign", value) if FormTextAlign::for_control(control.kind) => {
                    control.editing.text_align = FormTextAlign::from_vba(&value)?;
                    Vec::new()
                }
                ("wordwrap", value) if matches!(control.kind, ControlKind::Label | ControlKind::Button(_) | ControlKind::TextBox) => {
                    control.editing.caption_wrap = Some(address_flag(Some(&value), false)?);
                    Vec::new()
                }
                ("caption", Value::Text(value)) if control.kind.exposes_caption() => {
                    control.caption = value;
                    Vec::new()
                }
                ("value" | "text", Value::Text(value)) if control.kind.has_text_value() => {
                    if control.value == value {
                        Vec::new()
                    } else {
                        control.value = value;
                        vec![index]
                    }
                }
                ("value", value) if control.kind.toggles() => {
                    let selected = boolean_control_value(value)?;
                    form.select_control(index, selected)
                }
                ("groupname", Value::Text(group)) if control.kind == ControlKind::OptionButton => {
                    control.group = group;
                    let selected = control.selected();
                    form.select_control(index, selected)
                }
                ("triplestate", value) if control.kind.toggles() => {
                    control.triple_state = address_flag(Some(&value), false)?;
                    Vec::new()
                }
                ("value", value) if let Some(tabs) = &mut control.tabs => {
                    let next = range_geometry_argument(Some(&value))?
                        .and_then(|index| i32::try_from(index).ok())
                        .filter(|&index| index >= -1 && i64::from(index) < tabs.items.len() as i64)
                        .ok_or_else(|| HostError::new(380, "Invalid TabStrip value"))?;
                    if form.visibility.select_tab(index, tabs, next) {
                        vec![index]
                    } else {
                        Vec::new()
                    }
                }
                ("enabled", Value::Boolean(value)) => {
                    control.enabled = value;
                    Vec::new()
                }
                ("visible", Value::Boolean(value)) => {
                    control.visible = value;
                    Vec::new()
                }
                (name, value) if let ControlKind::Numeric(settings) = control.kind => {
                    if set_numeric_control(control, settings, name, value)? {
                        vec![index]
                    } else {
                        Vec::new()
                    }
                }
                _ => {
                    return Err(HostError::new(
                        438,
                        "Unsupported UserForm control property or value",
                    ));
                }
            };
            if matches!(name, "enabled" | "visible" | "value") {
                form.observe_control_focus(None);
            }
            self.pending_events
                .extend(changed.into_iter().map(|index| HostEvent {
                    procedure: format!("{}_Change", form.controls[index].name),
                    arguments: Vec::new(),
                    route: None,
                    context: None,
                }));
            return Ok(());
        }
        Err(HostError::new(438, "Unsupported UserForm assignment"))
    }

    fn set_control_source(&mut self, index: usize, address: String) -> Result<bool, HostError> {
        let control = &self
            .form
            .as_ref()
            .expect("A bound control belongs to a form")
            .controls[index];
        let previous = match control
            .editing
            .source
            .as_ref()
            .and_then(|source| source.cell)
        {
            Some((worksheet, row, column)) => self
                .sheet(worksheet)
                .ok()
                .map(|sheet| ControlSource::bound_value(control, sheet, row, column)),
            None => None,
        }
        .unwrap_or_else(|| control.value.clone());
        let previous = if control.editing.refedit_baseline.as_ref() == Some(&previous) {
            control.value.clone()
        } else {
            previous
        };
        let (source, next) = if address.is_empty() {
            (None, previous.clone())
        } else {
            let (worksheet, row, column) = form_binding::resolve_cell(
                self.staged.presentation(),
                self.active_worksheet,
                &address,
            )
            .map_err(|error| {
                HostError::new(380, format!("Invalid ControlSource: {error}"))
            })?;
            let next = ControlSource::bound_value(control, self.sheet(worksheet)?, row, column);
            (
                Some(ControlSource {
                    address,
                    cell: Some((worksheet, row, column)),
                }),
                next,
            )
        };
        let changed = previous != next;
        let control = &mut self
            .form
            .as_mut()
            .expect("A bound control belongs to a form")
            .controls[index];
        control.editing.refedit_baseline = None;
        control.editing.source = source;
        control.value = next;
        Ok(changed)
    }

    fn set_bound_control(&mut self, index: usize, input: BoundFormInput, user_edit: bool) -> Result<bool, HostError> {
        let control = self
            .form
            .as_deref()
            .and_then(|form| form.controls.get(index))
            .ok_or_else(|| HostError::new(380, "The bound control is unavailable"))?;
        if user_edit && control.editing.locked {
            return Ok(false);
        }
        let (worksheet, row, column) = control.editing.source.as_ref()
            .and_then(|source| source.cell)
            .ok_or_else(|| HostError::new(380, "The ControlSource is unavailable"))?;
        let sheet = self.sheet(worksheet)?;
        let current = ControlSource::bound_value(control, sheet, row, column);
        let (next, input) = match input {
            BoundFormInput::Text(text) => {
                let input = if text.is_empty() { CellInput::Clear } else { CellInput::Value(CellValue::Text(text.clone())) };
                (text, input)
            }
            BoundFormInput::Numeric(number, _) => {
                let ControlKind::Numeric(settings) = control.kind else {
                    return Err(HostError::new(380, "Expected a bound numeric control"));
                };
                if !settings.bounds().contains(&number) {
                    return Err(HostError::new(380, "Invalid numeric control property value"));
                }
                (number.to_string(), CellInput::Value(CellValue::Number(f64::from(number))))
            }
            BoundFormInput::Toggle(checked) => {
                let input = checked.map_or(CellInput::Clear, |value| CellInput::Value(CellValue::Bool(value)));
                (RuntimeControl::selected_text(checked).to_owned(), input)
            }
        };
        if control.kind == ControlKind::RefEdit && !user_edit {
            let changed = if control.editing.refedit_baseline.as_ref() == Some(&current) {
                control.value != next
            } else {
                current != next
            };
            let picker = &mut self.form.as_mut().expect("bound form").controls[index];
            picker.editing.refedit_baseline = Some(current);
            picker.value = next;
            return Ok(changed);
        }
        if current == next {
            if control.editing.refedit_baseline.as_ref() == Some(&current) && control.value != next {
                let picker = &mut self.form.as_mut().expect("bound form").controls[index];
                picker.editing.refedit_baseline = None;
                picker.value = next;
                return Ok(true);
            }
            return Ok(false);
        }
        let auto_tab = user_edit && control.kind == ControlKind::TextBox
            && control.editing.reaches_input_limit(&current, &next);
        self.write_range(
            worksheet,
            &[corners(row, column, row, column)],
            |_, _, _, _| Ok((input.clone(), None)),
        )?;
        if auto_tab && let Some(form) = self.form.as_deref_mut() {
            form.schedule_auto_tab(index);
        }
        Ok(true)
    }

    fn queue_form_change(&mut self, index: usize) {
        if let Some(form) = &self.form {
            self.pending_events.push(HostEvent {
                procedure: format!("{}_Change", form.controls[index].name),
                arguments: Vec::new(),
                route: None,
                context: None,
            });
        }
    }

    fn move_form_control(&mut self, index: usize, arguments: &[Value]) -> Result<Value, HostError> {
        if arguments.len() > 5 {
            return Err(HostError::new(450, "Move takes up to five arguments"));
        }
        let mut dimensions = [None; 4];
        for (axis, value) in arguments.iter().take(4).enumerate() {
            if *value != Value::Missing {
                dimensions[axis] = Some(form_point(value.clone(), axis >= 2)?);
            }
        }
        let layout = address_flag(arguments.get(4), false)?;
        let form = self.form.as_mut().expect("Move has a valid form control");
        let control = &mut form.controls[index];
        for (dimension, value) in [
            &mut control.left,
            &mut control.top,
            &mut control.width,
            &mut control.height,
        ]
        .into_iter()
        .zip(dimensions)
        {
            if let Some(value) = value {
                *dimension = value;
            }
        }
        let parent = control.parent;
        if layout {
            let (procedure, arguments) = match parent {
                None => ("UserForm_Layout".into(), Vec::new()),
                Some(parent) if form.controls[parent].kind == ControlKind::Page => {
                    let page = &form.controls[parent];
                    let multi_page = &form.controls[page.parent.expect("Page has a MultiPage")];
                    let tabs = multi_page.tabs.as_ref().expect("MultiPage has tabs");
                    let index = tabs
                        .items
                        .iter()
                        .position(|tab| tab.page == Some(parent))
                        .expect("Control belongs to a live page");
                    (
                        format!("{}_Layout", multi_page.name),
                        vec![Value::Long(index as i32)],
                    )
                }
                Some(parent) => (format!("{}_Layout", form.controls[parent].name), Vec::new()),
            };
            self.pending_events.push(HostEvent {
                procedure,
                arguments,
                route: None,
                context: None,
            });
        }
        Ok(Value::Empty)
    }

    fn move_form_controls(
        &mut self,
        parent: Option<usize>,
        arguments: &[Value],
    ) -> Result<Value, HostError> {
        let [x, y] = arguments else {
            return Err(HostError::new(450, "Controls.Move takes X and Y"));
        };
        if *x == Value::Missing || *y == Value::Missing {
            return Err(HostError::new(449, "Controls.Move requires X and Y"));
        }
        let dx = form_point(x.clone(), false)?;
        let dy = form_point(y.clone(), false)?;
        let form = self
            .form
            .as_mut()
            .expect("Move has a valid control collection");
        let positions = form
            .child_controls(parent)
            .map(|(index, control)| {
                let left = form_point(Value::Double(control.left + dx), false)?;
                let top = form_point(Value::Double(control.top + dy), false)?;
                Ok((index, left, top))
            })
            .collect::<Result<Vec<_>, HostError>>()?;
        for (index, left, top) in positions {
            form.controls[index].left = left;
            form.controls[index].top = top;
        }
        Ok(Value::Empty)
    }

    fn queue_sheet_event(
        &mut self,
        worksheet: SlideId,
        sheet_route: Option<u64>,
        workbook_event: bool,
        procedures: (&str, &str),
        areas: &[CellRange],
    ) -> Result<(), HostError> {
        let application_event = self.application_events.then(|| application_sheet_event(procedures.1)).flatten();
        if !*self.events_enabled || (sheet_route.is_none() && !workbook_event && application_event.is_none()) {
            return Ok(());
        }
        let arguments = if areas.is_empty() {
            Vec::new()
        } else {
            self.register_range(worksheet, Arc::from(areas), RangeView::Cells)?
                .into_iter()
                .collect()
        };
        self.queue_sheet_event_arguments(worksheet, sheet_route, workbook_event, procedures, arguments, application_event);
        Ok(())
    }

    fn queue_sheet_event_arguments(
        &mut self,
        worksheet: SlideId,
        sheet_route: Option<u64>,
        workbook_event: bool,
        procedures: (&str, &str),
        mut arguments: Vec<Value>,
        application_event: Option<&str>,
    ) {
        if let Some(route) = sheet_route {
            self.pending_events.push(HostEvent {
                route: Some(route),
                context: Some(worksheet.0),
                procedure: procedures.0.into(),
                arguments: arguments.clone(),
            });
        }
        if workbook_event || application_event.is_some() {
            if procedures.1 != "Workbook_Open" {
                arguments.insert(0, Value::Object(self.worksheet_object(worksheet)));
            }
            if workbook_event {
                self.pending_events.push(HostEvent {
                    route: Some(WORKBOOK_EVENT_ROUTE),
                    context: Some(worksheet.0),
                    procedure: procedures.1.into(),
                    arguments: arguments.clone(),
                });
            }
            if let Some(application_event) = application_event {
                if matches!(application_event, "WorkbookOpen" | "WorkbookNewSheet") {
                    arguments.insert(0, Value::Object(WORKBOOK_OBJECT));
                }
                self.pending_events.push(HostEvent {
                    route: None,
                    context: Some(worksheet.0),
                    procedure: format!("Application_{application_event}"),
                    arguments,
                });
            }
        }
    }

    fn external_active_range(&mut self, book: ObjectHandle, name: &str, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        let Some(Value::Object(sheet)) = self.member(book, "activesheet", &[])? else {
            return Err(HostError::new(1004, "No active external worksheet"));
        };
        self.member(sheet, name, arguments)
    }

    fn activate_worksheet(&mut self, sheet: SlideId) -> Result<Option<Value>, HostError> {
        self.ranges.opened_workbooks.active = None;
        let current = self.active_worksheet;
        if sheet != current {
            // Deactivate receives the old Me/Sh, but Excel has already switched ActiveSheet.
            self.pending_events.push(HostEvent {
                route: None,
                context: Some(sheet.0),
                procedure: SWITCH_WORKSHEET.into(),
                arguments: Vec::new(),
            });
            for (target, activated, procedures) in [
                (
                    current,
                    false,
                    ("Worksheet_Deactivate", "Workbook_SheetDeactivate"),
                ),
                (
                    sheet,
                    true,
                    ("Worksheet_Activate", "Workbook_SheetActivate"),
                ),
            ] {
                self.queue_sheet_event(
                    target,
                    self.activation_routes.get(&(target, activated)).copied(),
                    self.workbook_activation[usize::from(activated)],
                    procedures,
                    &[],
                )?;
            }
        }
        Ok(Some(Value::Empty))
    }

    fn switch_worksheet(&mut self, sheet: SlideId) {
        if let Some(mut previous) = self.selection.take() {
            previous.goto_scroll = None;
            self.sheet_selections.insert(previous.worksheet, previous);
        }
        self.selection = self
            .sheet_selections
            .remove(&sheet)
            .or_else(|| self.view_selection(sheet));
        self.active_worksheet = sheet;
        if self.me.is_none() || self.me == Some(WORKBOOK_OBJECT) {
            self.worksheet = sheet;
        }
    }

    fn view_selection(&self, worksheet: SlideId) -> Option<WorkbookSelection> {
        let view = &self.sheet(worksheet).ok()?.view;
        let (column, row) = view.active_cell.unwrap_or_default();
        Some(WorkbookSelection {
            goto_scroll: None,
            worksheet,
            row,
            column,
            areas: vec![
                view.selection
                    .unwrap_or_else(|| corners(row, column, row, column)),
            ],
        })
    }

    fn goto_selection(&mut self, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        if arguments.len() > 2 {
            return Err(HostError::new(
                450,
                "Application.Goto takes at most two arguments",
            ));
        }
        let scroll = address_flag(arguments.get(1), false)?;
        let range = match arguments.first() {
            None | Some(Value::Missing) => self
                .last_goto
                .ok_or_else(|| HostError::new(1004, "No previous Goto destination"))?,
            Some(Value::Object(range)) => *range,
            Some(Value::Text(address)) => self.goto_reference(address)?,
            _ => return Err(HostError::new(13, "Expected a range or reference for Goto")),
        };
        let previous = if let Some(book) = self.ranges.opened_workbooks.active {
            self.ranges.opened_workbooks.selection(book, false)?
        } else if let Some(selection) = self.selection.clone().or_else(|| self.view_selection(self.active_worksheet)) {
            self.register_range(selection.worksheet, selection.areas.into(), RangeView::Cells)?
                .unwrap_or(Value::Empty)
        } else {
            Value::Empty
        };
        if self.ranges.opened_workbooks.class(range).is_some() {
            self.ranges.opened_workbooks.goto_range(range, scroll)?;
            self.remember_goto_origin(previous);
            self.last_goto = Some(range);
            return Ok(Some(Value::Empty));
        }
        let target = self.range(range)?;
        if target.view == RangeView::Areas {
            return Err(HostError::new(13, "Expected a range for Goto"));
        }
        self.sheet(target.worksheet)?;
        self.activate_worksheet(target.worksheet)?;
        self.pending_events.push(HostEvent {
            route: None,
            context: Some(target.worksheet.0),
            procedure: GOTO_SELECTION.into(),
            arguments: vec![Value::Object(range), Value::Boolean(scroll), previous],
        });
        Ok(Some(Value::Empty))
    }

    fn remember_goto_origin(&mut self, previous: Value) {
        if let Value::Object(handle) = previous {
            if let Some(identity) = self.ranges.opened_workbooks.range_owner(handle) {
                self.previous_selections.push_origin(SelectionOrigin::External(handle, identity));
            } else if let Ok(range) = self.range(handle) {
                self.previous_selections.push(range);
            }
        }
    }

    fn previous_range(&mut self, origin: SelectionOrigin) -> Result<Option<Value>, HostError> {
        match origin {
            SelectionOrigin::Local(range) => self.register_range(range.worksheet, range.areas, range.view),
            SelectionOrigin::External(handle, _) => Ok(Some(Value::Object(handle))),
        }
    }

    fn previous_selections(&mut self, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        let history: Vec<_> = self
            .previous_selections
            .0
            .iter()
            .filter(|origin| match origin {
                SelectionOrigin::Local(range) => self.sheet(range.worksheet).is_ok(),
                SelectionOrigin::External(handle, identity) => self.ranges.opened_workbooks
                    .range_owner(*handle).is_some_and(|current| current.ptr_eq(identity)),
            })
            .cloned()
            .collect();
        match arguments {
            [] | [Value::Missing] if history.is_empty() => Ok(Some(Value::Empty)),
            [] | [Value::Missing] => {
                let bounds = vec![(1, history.len() as i32)];
                let mut ranges = Vec::with_capacity(history.len());
                for range in history {
                    if let Some(value) =
                        self.previous_range(range)?
                    {
                        ranges.push(value);
                    }
                }
                VbaArray::from_automation_values(bounds, ranges)
                    .map(|array| Some(Value::Array(Box::new(array))))
                    .ok_or_else(|| HostError::new(1004, "Previous selections are unavailable"))
            }
            [index] => {
                let index = index
                    .clone()
                    .into_integer()
                    .map_err(|(code, message)| HostError::new(code, message))?;
                let range = index
                    .checked_sub(1)
                    .and_then(|index| usize::try_from(index).ok())
                    .and_then(|index| history.into_iter().nth(index))
                    .ok_or_else(|| HostError::new(9, "Previous selection index is out of range"))?;
                self.previous_range(range)
            }
            _ => Err(HostError::new(
                450,
                "PreviousSelections takes one optional index",
            )),
        }
    }

    fn goto_reference(&mut self, address: &str) -> Result<ObjectHandle, HostError> {
        use ibis_calc::formula::{Expr, parse, r1c1_reference_to_a1};
        let worksheet = self.active_worksheet;
        let active = self.ranges.opened_workbooks.active;
        let reference = if let Some(book) = active {
            if let Some(handle) = self.ranges.opened_workbooks.goto_name(book, address)? {
                return Ok(handle);
            }
            None
        } else {
            self.defined_range_on(worksheet, address)?
        };
        let (worksheet, areas) = if let Some(reference) = reference {
            reference
        } else {
            let invalid = || HostError::new(1004, "Goto requires a reference in this workbook");
            let anchor = if let Some(book) = active {
                let Value::Object(handle) = self.ranges.opened_workbooks.selection(book, true)? else {
                    return Err(invalid());
                };
                let area = self.ranges.opened_workbooks.range_query(handle)?.ok_or_else(invalid)?.areas[0];
                Some((area.first_column, area.first_row))
            } else {
                self.selection.as_ref().map(|s| (s.column, s.row))
            };
            let address = r1c1_reference_to_a1(address.trim(), anchor).ok_or_else(invalid)?;
            let Expr::Ref(reference) = parse(&address).map_err(|_| invalid())? else {
                return Err(invalid());
            };
            let qualifier = reference.sheet.as_ref();
            if qualifier.is_some_and(|s| s.path.is_some() || s.last.is_some()) {
                return Err(invalid());
            }
            let external = match qualifier.and_then(|s| s.book.as_deref()) {
                Some(book) if book.to_lowercase() == self.book_name.to_lowercase() => None,
                Some(book) => Some(self.ranges.opened_workbooks.named(book).ok_or_else(invalid)?),
                None => active,
            };
            if let Some(book) = external {
                let area = corners(reference.start.row, reference.start.column, reference.end.row, reference.end.column);
                return self.ranges.opened_workbooks.goto_address(book, qualifier.map(|s| s.first.as_str()), area);
            }
            let (target, area) = self
                .local_reference_area(worksheet, reference)
                .ok_or_else(invalid)?;
            (target, vec![area])
        };
        self.register_range(worksheet, areas.into(), RangeView::Cells)?
            .and_then(|value| match value {
                Value::Object(handle) => Some(handle),
                _ => None,
            })
            .ok_or_else(|| HostError::new(1004, "Goto could not resolve the destination"))
    }

    fn local_reference_area(
        &self,
        worksheet: SlideId,
        reference: ibis_calc::formula::AreaRef,
    ) -> Option<(SlideId, CellRange)> {
        let target = if let Some(sheet) = reference.sheet {
            if sheet.path.is_some()
                || sheet.last.is_some()
                || sheet
                    .book
                    .as_deref()
                    .is_some_and(|book| book.to_lowercase() != self.book_name.to_lowercase())
            {
                return None;
            }
            let name = sheet.first.to_lowercase();
            self.staged
                .presentation()
                .slides
                .iter()
                .find(|slide| {
                    slide
                        .name
                        .as_ref()
                        .is_some_and(|label| label.to_lowercase() == name)
                })?
                .id
        } else {
            worksheet
        };
        let start = reference.start;
        let end = reference.end;
        Some((
            target,
            corners(start.row, start.column, end.row, end.column),
        ))
    }

    fn worksheet_object(&mut self, worksheet: SlideId) -> ObjectHandle {
        *self
            .ranges
            .sheet_handles
            .entry(worksheet)
            .or_insert_with(|| {
                let handle = WORKSHEET_HANDLE_MASK | self.ranges.sheets.len() as u64;
                self.ranges.sheets.push(worksheet);
                ObjectHandle(handle)
            })
    }

    fn queue_calculation(&mut self, worksheet: SlideId) -> Result<(), HostError> {
        if let Some(deferred) = &mut self.deferred_calculations {
            if !deferred.contains(&worksheet) {
                deferred.push(worksheet);
            }
            return Ok(());
        }
        if self.pending_events.iter().any(|event| {
            event.context == Some(worksheet.0) && matches!(event.procedure.as_str(),
                "Worksheet_Calculate" | "Workbook_SheetCalculate" | "Application_SheetCalculate")
        }) {
            return Ok(());
        }
        self.queue_sheet_event(
            worksheet,
            self.calculate_routes.get(&worksheet).copied(),
            self.workbook_calculate,
            ("Worksheet_Calculate", "Workbook_SheetCalculate"),
            &[],
        )
    }

    fn remember_spill_areas(&mut self) -> Result<(), HostError> {
        // The native pass can collapse a VBA spill to its anchor before
        // the project scheduler discovers readers of its former children.
        self.preceding_spills.clear();
        let document = self.staged.presentation();
        for (sheet, _) in ibis_doc_model::sheet_calc::worksheet_tabs(document) {
            let Some(sheet) = sheet else { continue };
            let Some(data) = ibis_doc_model::sheet_calc::worksheet_by_id(document, sheet) else { continue };
            for (&anchor, &area) in data.spills.iter() {
                if active_spill(data, anchor, area) {
                    if self.preceding_spills.len() >= MAX_CELL_WRITES {
                        return Err(HostError::new(7, "Spill dependency limit exceeded"));
                    }
                    self.preceding_spills.insert((sheet, anchor.0, anchor.1), area);
                }
            }
        }
        Ok(())
    }

    fn execute_recalculating(&mut self, calculation: SheetCommand) -> Result<(), HostError> {
        if matches!(calculation, SheetCommand::CalculateNow | SheetCommand::CalculateFullRebuild
            | SheetCommand::CalculateSheet { .. } | SheetCommand::CalculateRange { .. })
        {
            self.remember_spill_areas()?;
        }
        // Native recalculation does not know project functions and can
        // replace their numeric cache with #NAME? before VBA gets the pass.
        // Preserve only numeric formula inputs within this macro invocation.
        if self.staged.presentation().workbook.as_ref().is_some_and(|book| book.iterate)
            || matches!(calculation, SheetCommand::SetIterativeCalculation { iterate: true, .. })
        {
            let document = self.staged.presentation();
            let mut bytes = self.iteration_seeds.values().map(|(f, _)| f.len()).sum::<usize>();
            for (sheet, _) in ibis_doc_model::sheet_calc::worksheet_tabs(document) {
                let Some(sheet) = sheet else { continue };
                let Some(data) = ibis_doc_model::sheet_calc::worksheet_by_id(document, sheet) else { continue };
                for cell in data.cells.iter() {
                    let (Some(formula), CellValue::Number(value)) = (&cell.formula, &cell.value) else { continue };
                    let key = (sheet, cell.row, cell.column);
                    if let Some((previous, _)) = self.iteration_seeds.remove(&key) {
                        bytes -= previous.len();
                    }
                    if self.iteration_seeds.len() < MAX_CELL_WRITES && bytes + formula.len() <= MAX_CELL_TEXT_BYTES {
                        bytes += formula.len();
                        self.iteration_seeds.insert(key, (formula.to_string(), *value));
                    }
                }
            }
        }
        let command = Command::Sheet(calculation);
        let execute = || self.staged.execute(vec![command.clone()]);
        let (result, observed) = ibis_doc_model::sheet_command::observe_sheet_calculations(execute);
        result.map_err(|error| HostError::new(1004, error.to_string()))?;
        let sheets = match &command {
            Command::Sheet(SheetCommand::CalculateNow | SheetCommand::CalculateFullRebuild) =>
                ibis_doc_model::sheet_calc::worksheet_tabs(self.staged.presentation())
                    .filter_map(|(id, _)| id)
                    .collect(),
            Command::Sheet(SheetCommand::CalculateSheet { sheet }) => vec![*sheet],
            _ => observed,
        };
        self.commands.push(command);
        for sheet in sheets {
            self.queue_calculation(sheet)?;
        }
        Ok(())
    }

    fn bound_worksheet(&self, object: ObjectHandle) -> Option<SlideId> {
        let index = usize::try_from(object.0.checked_sub(WORKSHEET_HANDLE_MASK)?).ok()?;
        self.ranges.sheets.get(index).copied()
    }

    fn worksheets(&mut self, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        if arguments.is_empty() {
            return Ok(Some(Value::Object(WORKSHEETS_OBJECT)));
        }
        let sheet = match arguments {
            [Value::Text(name)] => {
                let name = name.to_lowercase();
                ibis_doc_model::sheet_calc::worksheet_tabs(self.staged.presentation()).find(|(_, tab)| tab.to_lowercase() == name)
            }
            [value] => {
                let index = excel_index(value, MAX_ROW).map_err(|error| {
                    if error.number == 1004 {
                        HostError::new(9, "Worksheet index is out of range")
                    } else {
                        error
                    }
                })?;
                ibis_doc_model::sheet_calc::worksheet_tabs(self.staged.presentation()).nth(index as usize)
            }
            _ => return Err(HostError::new(450, "Worksheets.Item takes one index")),
        }
        .and_then(|(id, _)| id)
        .ok_or_else(|| HostError::new(9, "Worksheet was not found"))?;
        Ok(Some(Value::Object(self.worksheet_object(sheet))))
    }

    fn sheet_tabs(&mut self, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        if arguments.is_empty() {
            return Ok(Some(Value::Object(SHEETS_OBJECT)));
        }
        let workbook = self.staged.presentation().workbook.as_ref()
            .ok_or_else(|| HostError::new(1004, "The workbook is unavailable"))?;
        let entry = match arguments {
            [Value::Missing] => return Err(HostError::new(449, "Sheets.Item requires Index")),
            [Value::Text(name)] => workbook.sheet_index(name).and_then(|index| workbook.sheets.get(index)),
            [index] => workbook.sheets.get(excel_index(index, MAX_ROW).map_err(|error| {
                if error.number == 1004 { HostError::new(9, "Sheet index is out of range") } else { error }
            })? as usize),
            _ => return Err(HostError::new(450, "Sheets.Item requires one Index")),
        }.ok_or_else(|| HostError::new(9, "Sheet was not found"))?;
        let sheet = entry.worksheet_id().filter(|_| !entry.other)
            .ok_or_else(|| HostError::new(438, "This sheet type is unavailable to VBA"))?;
        Ok(Some(Value::Object(self.worksheet_object(sheet))))
    }

    fn create_automation_object(&mut self, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        let (class, server) = match arguments {
            [] | [Value::Missing] | [Value::Missing, _] => {
                return Err(HostError::new(449, "CreateObject requires Class"));
            }
            [class] => (class, None),
            [class, server] => (class, Some(server)),
            _ => return Err(HostError::new(450, "CreateObject takes at most two arguments")),
        };
        let Value::Text(class) = class else {
            return Err(HostError::new(13, "CreateObject requires a class name"));
        };
        match server {
            None | Some(Value::Missing) => {}
            Some(Value::Text(server)) if server.is_empty() || server == "." => {}
            Some(Value::Text(_)) => {
                return Err(HostError::new(429, "This workbook host cannot create remote COM objects"));
            }
            _ => return Err(HostError::new(13, "CreateObject requires a server name")),
        }
        if class.eq_ignore_ascii_case("Scripting.FileSystemObject") {
            return self.ranges.file_system_objects.create().map(Some);
        }
        #[cfg(windows)]
        {
            if self.debugger.is_some() && class.to_ascii_lowercase().starts_with("adodb.") {
                return Err(HostError::new(70, "Workbook copy debugging cannot access external ADO providers"));
            }
            return self.ranges.automation.create(class).map(Some);
        }
        #[cfg(not(windows))]
        {
            let _ = class;
            Err(HostError::new(429, "Windows COM is unavailable"))
        }
    }

    fn get_automation_object(&mut self, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        let [path, class] = arguments else {
            return Err(HostError::new(450, "GetObject takes PathName and Class"));
        };
        let optional_text = |value: &Value| match value {
            Value::Missing => Ok(None),
            Value::Empty => Ok(Some(String::new())),
            Value::Text(text) => Ok(Some(text.clone())),
            Value::Null => Err(HostError::new(94, "Invalid use of Null")),
            _ => Err(HostError::new(13, "GetObject requires a text path or class")),
        };
        let path = optional_text(path)?;
        let class = optional_text(class)?;
        let app = class.as_deref().is_some_and(|class| class.eq_ignore_ascii_case("Excel.Application"));
        if path.as_deref() == Some("") {
            let class = class.ok_or_else(|| HostError::new(449, "GetObject requires Class with an empty PathName"))?;
            return self.create_automation_object(&[Value::Text(class)]);
        }
        if let Some(path) = path {
            let own_workbook = self.book_path.as_deref().is_some_and(|current| {
                let current = std::path::Path::new(current);
                let path = std::path::Path::new(&path);
                let expected = if path.is_absolute() { Some(current.as_os_str()) } else { current.file_name() };
                expected.is_some_and(|expected| {
                    if cfg!(windows) {
                        path.as_os_str().to_string_lossy().eq_ignore_ascii_case(&expected.to_string_lossy())
                    } else {
                        path.as_os_str() == expected
                    }
                })
            });
            let object = if own_workbook {
                Some(WORKBOOK_OBJECT)
            } else {
                self.ranges.opened_workbooks.existing_path(self.book_path.as_deref(), &path)
            }.ok_or_else(|| HostError::new(432, "The requested workbook object is not loaded in this session"))?;
            let workbook = class.as_deref().is_none_or(|class| {
                ["Excel.Sheet", "Excel.Sheet.8", "Excel.Sheet.12", "Excel.SheetMacroEnabled.12", "Excel.Workbook"]
                    .iter().any(|name| class.eq_ignore_ascii_case(name))
            });
            return match (app, workbook) {
                (true, _) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
                (_, true) => Ok(Some(Value::Object(object))),
                _ => Err(HostError::new(429, "The loaded workbook does not provide this Automation class")),
            };
        }
        if app {
            return Ok(Some(Value::Object(APPLICATION_OBJECT)));
        }
        let class = class.ok_or_else(|| HostError::new(449, "GetObject requires PathName or Class"))?;
        #[cfg(windows)]
        {
            if self.debugger.is_some() && class.to_ascii_lowercase().starts_with("adodb.") {
                return Err(HostError::new(70, "Workbook copy debugging cannot access external ADO providers"));
            }
            return self.ranges.automation.active(&class).map(Some);
        }
        #[cfg(not(windows))]
        {
            let _ = class;
            Err(HostError::new(429, "Windows COM is unavailable"))
        }
    }

    fn workbook_sheet_index(&self, worksheet: SlideId) -> Result<usize, HostError> {
        self.staged
            .presentation()
            .workbook
            .as_ref()
            .and_then(|book| {
                book.sheets
                    .iter()
                    .position(|sheet| sheet.worksheet_id() == Some(worksheet))
            })
            .ok_or_else(|| HostError::new(1004, "Sheet insertion reference is unavailable"))
    }

    fn local_macro_name<'b>(&self, specification: &'b str) -> Result<&'b str, HostError> {
        let unavailable = || HostError::new(1004, "Cannot run the specified VBA macro");
        let target = if let Some((workbook, target)) = specification.rsplit_once('!') {
            let workbook = workbook.trim();
            let workbook = workbook.strip_prefix('\'').and_then(|name| name.strip_suffix('\''))
                .map_or_else(|| workbook.to_owned(), |name| name.replace("''", "'"));
            let workbook = workbook.strip_prefix('[').and_then(|name| name.strip_suffix(']')).unwrap_or(&workbook);
            if !workbook.eq_ignore_ascii_case(&self.book_name) {
                return Err(unavailable());
            }
            target
        } else {
            specification
        };
        let target = target.trim();
        if target.is_empty() || target.len() > 512 {
            return Err(unavailable());
        }
        Ok(target)
    }

    fn schedule_macro(&mut self, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        if !self.ranges.scheduler_active || self.debugger.is_some() {
            return Err(HostError::new(1004, "OnTime is unavailable for this workbook session"));
        }
        if arguments.len() > 4 {
            return Err(HostError::new(450, "OnTime takes four arguments"));
        }
        let Some(earliest) = arguments.first().filter(|value| **value != Value::Missing) else {
            return Err(HostError::new(449, "OnTime requires EarliestTime"));
        };
        let Some(Value::Text(procedure)) = arguments.get(1) else {
            return Err(HostError::new(449, "OnTime requires a VBA procedure name"));
        };
        let name = self.local_macro_name(procedure)?.to_lowercase();
        let now = scheduler_clock();
        let earliest = schedule_seconds(earliest, now)?;
        let key = (earliest, name);
        if !address_flag(arguments.get(3), true)? {
            return self.scheduled_macros.remove(&key)
                .map(|_| Some(Value::Empty)).ok_or_else(|| HostError::new(1004, "The OnTime procedure is not scheduled"));
        }
        let latest = arguments.get(2).filter(|value| **value != Value::Missing)
            .map(|value| schedule_seconds(value, now)).transpose()?;
        if latest.is_some_and(|latest| latest < earliest) {
            return Err(HostError::new(1004, "LatestTime precedes EarliestTime"));
        }
        if self.scheduled_macros.len() >= 256 && !self.scheduled_macros.contains_key(&key) {
            return Err(HostError::new(28, "VBA scheduled procedure limit exceeded"));
        }
        self.scheduled_macros.insert(key, latest);
        Ok(Some(Value::Empty))
    }

    fn workbooks(&mut self, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        match arguments {
            [] => Ok(Some(Value::Object(WORKBOOKS_OBJECT))),
            [Value::Missing] => Err(HostError::new(449, "Workbooks.Item requires Index")),
            [Value::Text(name)] if name.to_lowercase() == self.book_name.to_lowercase() => {
                Ok(Some(Value::Object(WORKBOOK_OBJECT)))
            }
            [_] if self.caller.is_some() => self.caller.as_mut().unwrap().global("workbooks", arguments),
            [Value::Text(name)] => self.ranges.opened_workbooks.named(name)
                .map(|book| Some(Value::Object(book)))
                .ok_or_else(|| HostError::new(9, "Workbook is not open")),
            [_] if self.ranges.isolated_addin => Err(HostError::new(9, "Workbook is not open")),
            [index] => {
                let count = self.ranges.opened_workbooks.handles().count() as u32;
                let index = excel_index(index, count).map_err(|error| {
                    if error.number == 1004 {
                        HostError::new(9, "Workbook is not open")
                    } else {
                        error
                    }
                })?;
                let object = if index == 0 {
                    WORKBOOK_OBJECT
                } else {
                    self.ranges.opened_workbooks.handles().nth(index as usize - 1)
                        .expect("validated workbook index")
                };
                Ok(Some(Value::Object(object)))
            }
            _ => Err(HostError::new(450, "Workbooks.Item takes one argument")),
        }
    }

    fn adjacent_worksheet(
        &mut self,
        sheet: SlideId,
        next: bool,
    ) -> Result<Option<Value>, HostError> {
        let index = self.workbook_sheet_index(sheet)?;
        let adjacent = if next {
            index.checked_add(1)
        } else {
            index.checked_sub(1)
        };
        let presentation = self.staged.presentation();
        let entry = adjacent.and_then(|index| presentation.workbook.as_ref()?.sheets.get(index));
        let Some(entry) = entry else {
            return Ok(Some(Value::Nothing));
        };
        let worksheet = entry
            .worksheet_id()
            .filter(|_| !entry.other)
            .ok_or_else(|| HostError::new(438, "The adjacent sheet is unavailable to VBA"))?;
        Ok(Some(Value::Object(self.worksheet_object(worksheet))))
    }

    fn sheet_insertion_reference(
        &self,
        arguments: &[Value],
    ) -> Result<Option<(SlideId, bool)>, HostError> {
        let reference = |value: Option<&Value>| match value {
            None | Some(Value::Missing) => Ok(None),
            Some(Value::Object(object)) => self
                .bound_worksheet(*object)
                .map(Some)
                .ok_or_else(|| HostError::new(13, "Expected a Worksheet reference")),
            Some(Value::Nothing) => Err(HostError::new(91, "Object variable not set")),
            _ => Err(HostError::new(13, "Expected a Worksheet reference")),
        };
        let before = reference(arguments.first())?;
        let after = reference(arguments.get(1))?;
        match (before, after) {
            (Some(_), Some(_)) => Err(HostError::new(1004, "Specify either Before or After")),
            (Some(sheet), None) => Ok(Some((sheet, false))),
            (None, Some(sheet)) => Ok(Some((sheet, true))),
            (None, None) => Ok(None),
        }
    }

    fn move_worksheet(
        &mut self,
        worksheet: SlideId,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > 2 {
            return Err(HostError::new(450, "Worksheet.Move takes two arguments"));
        }
        let (anchor, after) = self.sheet_insertion_reference(arguments)?.ok_or_else(|| {
            HostError::new(
                1004,
                "Moving a worksheet requires a target in this workbook",
            )
        })?;
        let source = self.workbook_sheet_index(worksheet)?;
        let anchor = self.workbook_sheet_index(anchor)?;
        if source != anchor {
            // The destination index is relative to the list with the moved sheet removed.
            let destination = anchor + usize::from(after) - usize::from(source < anchor);
            if source != destination {
                self.execute_recalculating(SheetCommand::MoveSheet {
                    sheet: worksheet,
                    to: destination,
                })?;
            }
        }
        Ok(Some(Value::Empty))
    }

    fn copy_worksheet(&mut self, worksheet: SlideId, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        if arguments.len() > 2 {
            return Err(HostError::new(450, "Worksheet.Copy takes two arguments"));
        }
        let (anchor, after) = self.sheet_insertion_reference(arguments)?.ok_or_else(|| {
            HostError::new(1004, "Copy to a new workbook is unavailable")
        })?;
        if self.added_sheets >= 255 {
            return Err(HostError::new(28, "VBA worksheet creation limit exceeded"));
        }

        let presentation = self.staged.presentation();
        let source = self.workbook_sheet_index(worksheet)?;
        let anchor = self.workbook_sheet_index(anchor)?;
        let book = presentation.workbook.as_ref().unwrap();
        let original = &book.sheets[source];
        let state = original.state;
        let target = if after
            && !book.sheets[anchor..].iter().any(|entry| entry.state == ibis_doc_model::SheetState::Visible)
        {
            book.sheets.iter().rposition(|entry| entry.state == ibis_doc_model::SheetState::Visible)
                .map_or(anchor + 1, |index| index + 1)
        } else {
            anchor + usize::from(after)
        };
        if self.ranges.worksheet_code_names.get(&worksheet).is_some_and(|code_name| {
            self.ranges.workbook_source.as_ref().is_some_and(|source| {
                crate::vba_inspector::workbook_module_has_source(source, code_name).unwrap_or(true)
            })
        }) {
            return Err(HostError::new(1004, "Worksheet.Copy cannot preserve the sheet code module"));
        }
        let name = ibis_doc_model::sheet_ops::copy_sheet_name(presentation, &original.name);
        let pivot_names = ibis_doc_model::sheet_command::worksheet_copy_pivot_names(presentation, worksheet)
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        let canvas = presentation.slide(worksheet)
            .or_else(|| original.hidden.as_ref()?.detached_worksheet.as_ref().map(|detached| &detached.canvas));
        let copy = self.document.ids().new_slide_id();
        let shape = self.document.ids().new_shape_id();
        let mut pending_charts = Vec::new();
        let mut drawings = if let Some(canvas) = canvas {
            Self::copy_worksheet_drawings(
                self.document.ids(), canvas, copy, self.ranges.workbook_source.as_ref(),
                (&original.name, &name), &pivot_names, &mut pending_charts,
            )?
        } else {
            Vec::new()
        };
        let mut commands = vec![Command::Sheet(SheetCommand::CopySheet {
            sheet: worksheet, name, new_slide: copy, shape,
        })];
        commands.append(&mut drawings);
        if target != source + 1 {
            commands.push(Command::Sheet(SheetCommand::MoveSheet { sheet: copy, to: target }));
        }
        if state != ibis_doc_model::SheetState::Visible {
            commands.push(Command::Sheet(SheetCommand::SetSheetVisibility {
                sheet: copy, index: target, state, shape,
            }));
        }
        let (execution, recalculated) = ibis_doc_model::sheet_command::observe_sheet_calculations(|| {
            self.staged.execute(commands.clone())
        });
        execution.map_err(|error| HostError::new(1004, error.to_string()))?;
        self.pending_charts.extend(pending_charts);
        self.commands.extend(commands);
        self.added_sheets += 1;
        for sheet in recalculated {
            self.queue_calculation(sheet)?;
        }
        if state == ibis_doc_model::SheetState::Visible {
            self.activate_worksheet(copy)?;
        }
        self.queue_sheet_event(copy, None, self.workbook_new_sheet, ("", "Workbook_NewSheet"), &[])?;
        Ok(Some(Value::Empty))
    }

    fn copy_worksheet_drawings(
        ids: &mut ibis_doc_model::Presentation,
        original: &ibis_doc_model::Slide,
        destination: SlideId,
        source: Option<&Arc<ibis_formats::Source>>,
        sheet_names: (&str, &str),
        pivot_names: &[(String, String)],
        pending_charts: &mut Vec<charts::PendingChart>,
    ) -> Result<Vec<Command>, HostError> {
        use ibis_doc_model::{GroupMember, ShapeGroup, ShapeId, ShapeKind};
        use std::collections::HashMap;

        let unsupported = || HostError::new(1004, "Worksheet.Copy cannot preserve the sheet drawings");
        if !original.shape_glues.is_empty() || !original.group_links.is_empty() {
            return Err(unsupported());
        }
        let drawings = original.shapes.iter().filter(|shape| !matches!(shape.kind, ShapeKind::Sheet(_)));
        let mut commands = Vec::new();
        let mut shapes = Vec::new();
        let mut copied_ids = HashMap::new();
        for (index, shape) in drawings.enumerate() {
            if index >= MAX_RANGE_OBJECTS || !matches!(shape.kind, ShapeKind::TextBox(_) | ShapeKind::Auto(_) | ShapeKind::Line(_) | ShapeKind::Picture(_) | ShapeKind::Chart(_)) {
                return Err(unsupported());
            }
            let previous = shape.id;
            let mut clone = shape.clone();
            clone.id = ids.new_shape_id();
            let shape = clone.id;
            copied_ids.insert(previous, shape);
            if let ShapeKind::Chart(chart) = &mut clone.kind {
                let source = source.ok_or_else(unsupported)?;
                if let Some((_, name)) = pivot_names.iter().find(|(old, _)| {
                    ibis_doc_model::pivot::pivot_source_matches(chart.pivot_source.as_deref(), Some(sheet_names.0), old)
                }) {
                    chart.pivot_source = Some(format!("{}!{name}", ibis_calc::formula::quote_sheet(sheet_names.1)));
                }
                if source.duplicate_sheet_chart(previous, shape, chart, sheet_names.0, sheet_names.1)
                    .map_err(|error| HostError::new(1004, error.to_string()))?
                {
                    pending_charts.push(charts::PendingChart::new(source.clone(), shape));
                }
            }
            let slide = destination;
            shapes.push((index + 1, clone));
            if let Some(name) = original.shape_names.get(&previous) {
                commands.push(Command::SetShapeName { slide, shape, name: name.clone() });
            }
            if let Some(alt_text) = original.shape_alt_texts.get(&previous) {
                commands.push(Command::SetShapeAltText { slide, shape, alt_text: alt_text.clone() });
            }
            if let Some(&placement) = original.shape_placements.get(&previous) {
                commands.push(Command::SetShapePlacement { slide, shape, placement });
            }
            if let Some(&print) = original.shape_prints.get(&previous) {
                commands.push(Command::SetShapePrint { slide, shape, print });
            }
            if let Some(link) = original.shape_links.get(&previous) {
                commands.push(Command::SetShapeLink { slide, shape, link: Some(link.clone()) });
            }
            if let Some(tooltip) = original.shape_link_tooltips.get(&previous) {
                commands.push(Command::SetShapeLinkTooltip { slide, shape, tooltip: Some(tooltip.clone()) });
            }
            if let Some(formula) = original.shape_formulas.get(&previous) {
                let formula = ibis_calc::formula::rename_sheet(formula, sheet_names.0, sheet_names.1);
                commands.push(Command::SetShapeFormula { slide, shape, formula: Some(formula) });
            }
            if original.hidden_shapes.contains(&previous) {
                commands.push(Command::SetShapeHidden { slide, shape, hidden: true });
            }
            if original.aspect_locked.contains(&previous) {
                commands.push(Command::SetAspectLocked { slide, shape, locked: true });
            }
            if original.decorative_shapes.contains(&previous) {
                commands.push(Command::SetShapeDecorative { slide, shape, decorative: true });
            }
        }
        if !shapes.is_empty() {
            commands.insert(0, Command::InsertShape { slide: destination, shapes });
        }
        fn copy_group(
            group: &ShapeGroup, copied_ids: &HashMap<ShapeId, ShapeId>,
        ) -> Option<ShapeGroup> {
            if group.has_unmodelled_children || group.children.is_empty() {
                return None;
            }
            let mut copy = group.clone();
            copy.children = group.children.iter().map(|member| match member {
                GroupMember::Shape(id) => copied_ids.get(id).copied().map(GroupMember::Shape),
                GroupMember::Group(group) => Some(GroupMember::Group(Box::new(copy_group(group, copied_ids)?))),
            }).collect::<Option<_>>()?;
            Some(copy)
        }
        if !original.groups.is_empty() {
            for group in &original.groups {
                let leaves = group.leaf_shape_ids();
                let mut properties = leaves.iter().map(|id| (
                    original.shape_placements.get(id).copied().unwrap_or_default(),
                    original.shape_prints.get(id).copied().unwrap_or(true),
                ));
                let first = properties.next().ok_or_else(unsupported)?;
                if properties.any(|properties| properties != first) {
                    return Err(unsupported());
                }
            }
            let groups = original.groups.iter().map(|group| copy_group(group, &copied_ids))
                .collect::<Option<_>>().ok_or_else(unsupported)?;
            commands.push(Command::SetShapeGroups { slide: destination, groups });
        }
        Ok(commands)
    }

    fn set_worksheet_visibility(
        &mut self,
        worksheet: SlideId,
        arguments: &[Value],
        value: &Value,
    ) -> Result<(), HostError> {
        use ibis_doc_model::SheetState;

        let state = requested_sheet_visibility(arguments, value)?;
        let index = self.workbook_sheet_index(worksheet)?;
        let presentation = self.staged.presentation();
        let book = presentation.workbook.as_ref().unwrap();
        if state == book.sheets[index].state {
            return Ok(());
        }
        let replacement = if state != SheetState::Visible && worksheet == self.active_worksheet {
            Some(self.worksheet_delete_replacement(worksheet)?)
        } else {
            None
        };
        let shape = self.document.ids().new_shape_id();
        self.execute_recalculating(SheetCommand::SetSheetVisibility { sheet: worksheet, index, state, shape })?;
        if let Some(replacement) = replacement {
            self.activate_worksheet(replacement)?;
        }
        Ok(())
    }

    fn worksheet_delete_replacement(&self, sheet: SlideId) -> Result<SlideId, HostError> {
        let workbook = self
            .staged
            .presentation()
            .workbook
            .as_deref()
            .ok_or_else(|| HostError::new(1004, "Workbook unavailable"))?;
        if workbook
            .protection
            .as_ref()
            .is_some_and(|p| p.lock_structure)
        {
            return Err(HostError::new(1004, "Workbook structure is protected"));
        }
        let index = self.workbook_sheet_index(sheet)?;
        workbook.sheets[index + 1..]
            .iter()
            .chain(workbook.sheets[..index].iter().rev())
            .filter_map(|entry| entry.slide)
            .find(|id| !self.deleting.contains(id) && self.sheet(*id).is_ok())
            .ok_or_else(|| HostError::new(1004, "The workbook requires a visible worksheet"))
    }

    fn delete_worksheet(
        &mut self,
        sheet: SlideId,
        confirmed: bool,
    ) -> Result<Option<Value>, HostError> {
        if self.display_alerts && !confirmed {
            return Err(HostError::new(
                1004,
                "Worksheet.Delete requires confirmation or Application.DisplayAlerts = False",
            ));
        }
        if self.deleting.contains(&sheet) {
            return Err(HostError::new(
                1004,
                "Worksheet deletion is already in progress",
            ));
        }
        self.worksheet_delete_replacement(sheet)?;
        let event_count = self.pending_events.len();
        self.queue_sheet_event(
            sheet,
            self.before_delete_routes.get(&sheet).copied(),
            self.workbook_before_delete,
            BEFORE_DELETE,
            &[],
        )?;
        if self.pending_events.len() == event_count {
            self.finish_worksheet_delete(sheet)?;
        } else {
            self.pending_events.push(HostEvent {
                route: None,
                context: Some(sheet.0),
                procedure: DELETE_WORKSHEET.into(),
                arguments: Vec::new(),
            });
        }
        Ok(Some(Value::Boolean(true)))
    }

    fn finish_worksheet_delete(&mut self, sheet: SlideId) -> Result<(), HostError> {
        let replacement = self.worksheet_delete_replacement(sheet)?;
        self.execute_recalculating(SheetCommand::DeleteSheet { sheet })?;
        if self.active_worksheet == sheet {
            self.selection = None;
            self.switch_worksheet(replacement);
            self.queue_sheet_event(
                replacement,
                self.activation_routes.get(&(replacement, true)).copied(),
                self.workbook_activation[1],
                ("Worksheet_Activate", "Workbook_SheetActivate"),
                &[],
            )?;
        }
        self.sheet_selections.remove(&sheet);
        self.selection_permissions.remove(&sheet);
        self.previous_selections
            .0
            .retain(|entry| !matches!(entry, SelectionOrigin::Local(range) if range.worksheet == sheet));
        if self
            .last_goto
            .is_some_and(|handle| self.range(handle).is_err()
                && self.ranges.opened_workbooks.range_owner(handle).is_none())
        {
            self.last_goto = None;
        }
        Ok(())
    }

    fn worksheet_add_count(&self, arguments: &[Value]) -> Result<usize, HostError> {
        const XL_WORKSHEET: i64 = -4167;
        const MAX_ADDED_WORKSHEETS: usize = 255;
        if arguments.len() > 4 {
            return Err(HostError::new(450, "Worksheets.Add takes four arguments"));
        }
        if range_geometry_argument(arguments.get(3))?.unwrap_or(XL_WORKSHEET) != XL_WORKSHEET {
            return Err(HostError::new(
                1004,
                "Only ordinary worksheets can be added",
            ));
        }
        let count = range_geometry_argument(arguments.get(2))?.unwrap_or(1);
        if count <= 0 {
            return Err(HostError::new(1004, "Worksheet count must be positive"));
        }
        let count = count as usize;
        if count > MAX_ADDED_WORKSHEETS - self.added_sheets {
            return Err(HostError::new(28, "VBA worksheet creation limit exceeded"));
        }
        Ok(count)
    }

    fn add_worksheets(&mut self, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        let (anchor, after) = self
            .sheet_insertion_reference(arguments)?
            .unwrap_or((self.active_worksheet, false));
        let count = self.worksheet_add_count(arguments)?;
        let presentation = self.staged.presentation();
        let workbook = presentation
            .workbook
            .as_deref()
            .ok_or_else(|| HostError::new(1004, "Workbook unavailable"))?;
        let index = self.workbook_sheet_index(anchor)? + usize::from(after);
        let mut next_name = workbook.sheets.len() + 1;
        let mut commands = Vec::with_capacity(count);
        let mut created = Vec::with_capacity(count);
        for index in index..index + count {
            let name = loop {
                let name = format!("Sheet{next_name}");
                next_name += 1;
                if ibis_doc_model::sheet_ops::valid_sheet_name(presentation, &name, None) {
                    break name;
                }
            };
            let sheet = self.document.ids().new_slide_id();
            let shape = self.document.ids().new_shape_id();
            commands.push(Command::Sheet(SheetCommand::AddSheet {
                index,
                name,
                sheet,
                shape,
            }));
            created.push(sheet);
        }
        self.staged
            .execute(commands.clone())
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.extend(commands);
        self.added_sheets += count;

        let active = created[0];
        self.activate_worksheet(active)?;
        for worksheet in created {
            self.queue_sheet_event(
                worksheet,
                None,
                self.workbook_new_sheet,
                ("", "Workbook_NewSheet"),
                &[],
            )?;
        }
        Ok(Some(Value::Object(self.worksheet_object(active))))
    }

    fn worksheet_member(
        &mut self,
        sheet: SlideId,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        self.sheet(sheet)?;
        match (name, arguments) {
            #[cfg(not(target_family = "wasm"))]
            ("exportasfixedformat", _) => self.export_as_fixed_format(Some(sheet), None, arguments),
            ("printout", _) => self.print_out(Some(sheet), arguments),
            ("printpreview", _) => self.print_preview(Some(sheet), arguments),
            ("autofiltermode", []) => Ok(Some(Value::Boolean(
                self.sheet(sheet)?.auto_filter.is_some(),
            ))),
            ("filtermode", []) => Ok(Some(Value::Boolean(
                !self.sheet(sheet)?.filtered_rows.is_empty(),
            ))),
            (name @ ("consolidationsources" | "consolidationoptions" | "consolidationfunction"), []) => {
                let settings = self.sheet(sheet)?.data_consolidate.as_ref();
                range_consolidate::worksheet_consolidation_member(settings, name).map(Some)
            }
            ("consolidationsources" | "consolidationoptions" | "consolidationfunction", _) => {
                Err(HostError::new(450, "Worksheet consolidation properties take no arguments"))
            }
            ("showalldata", []) => self.show_all_data(sheet),
            ("sort", []) => self.sort_object(sort_objects::Owner::Worksheet(sheet)),
            ("sort", _) => Err(HostError::new(450, "Worksheet.Sort takes no arguments")),
            ("autofilter", []) => self.worksheet_auto_filter(sheet),
            ("autofilter" | "autofiltermode" | "filtermode" | "showalldata", _) => Err(
                HostError::new(450, "Worksheet filter members take no arguments"),
            ),
            ("tab", []) => Ok(Some(self.worksheet_tab(sheet))),
            ("tab", _) => Err(HostError::new(450, "Worksheet.Tab takes no arguments")),
            ("protection", []) => Ok(Some(self.worksheet_protection(sheet))),
            ("protection", _) => Err(HostError::new(450, "Worksheet.Protection takes no arguments")),
            ("outline", []) => Ok(Some(self.worksheet_outline(sheet))),
            ("outline", _) => Err(HostError::new(450, "Worksheet.Outline takes no arguments")),
            ("pagesetup", []) => Ok(Some(self.page_setup(sheet))),
            ("pagesetup", _) => Err(HostError::new(
                450,
                "Worksheet.PageSetup takes no arguments",
            )),
            ("move", arguments) => self.move_worksheet(sheet, arguments),
            ("copy", arguments) => self.copy_worksheet(sheet, arguments),
            ("delete", []) => self.delete_worksheet(sheet, false),
            ("paste", arguments) => self.paste_worksheet(sheet, arguments),
            ("evaluate", arguments) => self.evaluate(sheet, arguments),
            ("chartobjects", arguments) => self.chart_objects(sheet, arguments),
            ("pivottables", arguments) => self.worksheet_pivot_tables(sheet, arguments),
            ("shapes", arguments) => self.worksheet_shapes(sheet, arguments),
            ("comments", arguments) => self.worksheet_comments(sheet, arguments),
            ("commentsthreaded", arguments) => self.worksheet_threaded_comments(sheet, arguments),
            ("listobjects", arguments) => self.worksheet_list_objects(sheet, arguments),
            ("hyperlinks", arguments) => {
                self.hyperlinks(range_hyperlinks::Scope::Sheet(sheet), arguments)
            }
            ("parent", []) => Ok(Some(Value::Object(WORKBOOK_OBJECT))),
            ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
            ("names", _) => self.names(Some(sheet), arguments),
            (
                "protect"
                | "unprotect"
                | "protectcontents"
                | "protectdrawingobjects"
                | "protectscenarios"
                | "enableselection",
                _,
            ) => self.worksheet_protection_member(sheet, name, arguments),
            ("name", []) => {
                Ok(ibis_doc_model::sheet_calc::worksheet_tabs(self.staged.presentation()).find(|(id, _)| *id == Some(sheet))
                    .map(|(_, tab)| Value::Text(tab.to_owned())))
            }
            ("visible", []) => {
                let state = self.staged.presentation().workbook.as_ref()
                    .and_then(|book| book.sheets.iter().find(|entry| entry.worksheet_id() == Some(sheet)))
                    .map_or(ibis_doc_model::SheetState::Visible, |entry| entry.state);
                Ok(Some(worksheet_visibility(state)))
            }
            ("codename", []) => Ok(Some(Value::Text(
                self.ranges
                    .worksheet_code_names
                    .get(&sheet)
                    .cloned()
                    .unwrap_or_default(),
            ))),
            ("index", []) => {
                let presentation = self.staged.presentation();
                let index = presentation
                    .workbook
                    .as_ref()
                    .and_then(|book| {
                        book.sheets
                            .iter()
                            .position(|entry| entry.worksheet_id() == Some(sheet))
                    })
                    .or_else(|| presentation.slide_index(sheet))
                    .ok_or_else(|| HostError::new(9, "Worksheet index is unavailable"))?;
                Ok(Some(Value::Long(index as i32 + 1)))
            }
            ("next" | "previous", []) => self.adjacent_worksheet(sheet, name == "next"),
            ("next" | "previous", _) => Err(HostError::new(
                450,
                "Worksheet.Next and Previous take no arguments",
            )),
            ("usedrange", []) => {
                let used = worksheet_used_range(self.sheet(sheet)?);
                self.register_range(sheet, Arc::from([used]), RangeView::Cells)
            }
            ("standardheight", []) => Ok(Some(Value::Double(
                self.sheet(sheet)?.default_row as f64 / EMU_PER_POINT as f64,
            ))),
            ("standardwidth", []) => Ok(Some(Value::Double(
                axis_visibility::column_width_characters(
                    self.staged.presentation(),
                    self.sheet(sheet)?.default_column,
                ),
            ))),
            ("standardheight" | "standardwidth", _) => Err(HostError::new(
                450,
                "Worksheet standard dimensions take no arguments",
            )),
            ("select", []) if self.staged.presentation().slide(sheet).is_none() => {
                Err(HostError::new(1004, "A hidden worksheet cannot be selected"))
            }
            ("select", []) | ("activate", []) => self.activate_worksheet(sheet),
            ("activate", _) => Err(HostError::new(450, "Worksheet.Activate takes no arguments")),
            ("resetallpagebreaks", []) => {
                self.reset_manual_page_breaks(sheet)?;
                Ok(Some(Value::Empty))
            }
            ("resetallpagebreaks", _) => Err(HostError::new(
                450,
                "Worksheet.ResetAllPageBreaks takes no arguments",
            )),
            ("calculate", []) => {
                self.execute_recalculating(SheetCommand::CalculateSheet { sheet })?;
                Ok(Some(Value::Empty))
            }
            ("calculate", _) => Err(HostError::new(
                450,
                "Worksheet.Calculate takes no arguments",
            )),
            ("range" | "cells" | "rows" | "columns", _) => {
                let previous = std::mem::replace(&mut self.worksheet, sheet);
                let result = self.local_grid_member(name, arguments);
                self.worksheet = previous;
                result
            }
            _ => Ok(None),
        }
    }

    fn local_grid_member(&mut self, name: &str, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        match (name, arguments) {
            ("range", arguments) => self.range_from_arguments(self.worksheet, None, arguments),
            ("cells", []) => self.range_object(CellRange {
                first_row: 0,
                last_row: MAX_ROW,
                first_column: 0,
                last_column: MAX_COLUMN,
            }),
            ("cells", arguments) => self.range_item(
                &RangeObject {
                    worksheet: self.worksheet,
                    areas: Arc::from([corners(0, 0, MAX_ROW, MAX_COLUMN)]),
                    view: RangeView::Cells,
                    areas_parent: None,
                },
                arguments,
            ),
            ("rows" | "columns", arguments) => self.range_axis(
                self.worksheet,
                corners(0, 0, MAX_ROW, MAX_COLUMN),
                if name == "rows" {
                    RangeView::Rows
                } else {
                    RangeView::Columns
                },
                arguments,
            ),
            _ => Ok(None),
        }
    }

    fn range_object(&mut self, range: CellRange) -> Result<Option<Value>, HostError> {
        self.register_range(self.worksheet, Arc::from([range]), RangeView::Cells)
    }

    fn range_from_arguments(
        &mut self,
        worksheet: SlideId,
        origin: Option<CellRange>,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let areas = match arguments {
            [] | [Value::Missing] | [Value::Missing, _] => {
                return Err(HostError::new(449, "Cell1 is required"));
            }
            [Value::Text(address)] | [Value::Text(address), Value::Missing] => {
                return self.range_from_address(worksheet, origin, address);
            }
            [Value::Object(_)] | [Value::Object(_), Value::Missing] if origin.is_some() => {
                return Err(HostError::new(
                    1004,
                    "A single relative address must be a string",
                ));
            }
            [start, end] => {
                let start = self.range_endpoint(worksheet, start)?;
                let end = self.range_endpoint(worksheet, end)?;
                let range = corners(
                    start.first_row.min(end.first_row),
                    start.first_column.min(end.first_column),
                    start.last_row.max(end.last_row),
                    start.last_column.max(end.last_column),
                );
                let range = match origin {
                    Some(origin) => shift_range(
                        range,
                        i64::from(origin.first_row),
                        i64::from(origin.first_column),
                    )?,
                    None => range,
                };
                vec![range]
            }
            _ => return Err(HostError::new(450, "Invalid worksheet arguments")),
        };
        self.register_range(worksheet, areas.into(), RangeView::Cells)
    }

    fn range_from_address(
        &mut self,
        worksheet: SlideId,
        origin: Option<CellRange>,
        address: &str,
    ) -> Result<Option<Value>, HostError> {
        let mut sheet = None;
        let mut areas = Vec::new();
        for part in address.split(',') {
            let (part_sheet, part_areas) = if part.contains('#') {
                (worksheet, vec![spill_address(self.sheet(worksheet)?, part, origin)?])
            } else {
                self.resolve_address_part(worksheet, origin, part)?
            };
            if sheet.is_some_and(|sheet| sheet != part_sheet) {
                return Err(HostError::new(1004, "Range areas must be on one worksheet"));
            }
            if areas.len() + part_areas.len() > MAX_RANGE_AREAS {
                return Err(HostError::new(1004, "Too many Range areas"));
            }
            sheet = Some(part_sheet);
            areas.extend(part_areas);
        }
        self.register_range(sheet.unwrap_or(worksheet), areas.into(), RangeView::Cells)
    }

    fn resolve_address_part(
        &mut self,
        worksheet: SlideId,
        origin: Option<CellRange>,
        part: &str,
    ) -> Result<(SlideId, Vec<CellRange>), HostError> {
        if let Ok(area) = parse_range_at(part, origin) {
            return Ok((worksheet, vec![area]));
        }
        let mut terms = part.split_ascii_whitespace();
        let first = terms.next().ok_or_else(|| HostError::new(1004, "Missing Range address"))?;
        let (sheet, mut areas) = self.resolve_address_span(worksheet, first)?;
        for term in terms {
            let (other, right) = self.resolve_address_span(worksheet, term)?;
            if sheet != other {
                return Err(HostError::new(1004, "Range intersection spans worksheets"));
            }
            areas = self.intersect_areas(&areas, &right)?;
            if areas.is_empty() {
                return Err(HostError::new(1004, "The range intersection is empty"));
            }
        }
        if let Some(base) = origin {
            for area in &mut areas {
                *area = shift_range(*area, i64::from(base.first_row), i64::from(base.first_column))?;
            }
        }
        Ok((sheet, areas))
    }

    fn resolve_address_span(
        &self,
        worksheet: SlideId,
        term: &str,
    ) -> Result<(SlideId, Vec<CellRange>), HostError> {
        let resolve = |term: &str| {
            let error = match parse_rectangle(term) {
                Ok(area) => return Ok((worksheet, vec![area])),
                Err(error) => error,
            };
            self.defined_range_on(worksheet, term)?.ok_or(error)
        };
        if let Ok(area) = parse_rectangle(term) {
            return Ok((worksheet, vec![area]));
        }
        let Some((left, right)) = term.split_once(':') else {
            return resolve(term);
        };
        let (sheet, left) = resolve(left)?;
        let (other, right) = resolve(right)?;
        if sheet != other {
            return Err(HostError::new(1004, "Range endpoints span worksheets"));
        }
        let bounds = left.into_iter().chain(right).reduce(|a, b| CellRange {
            first_row: a.first_row.min(b.first_row), last_row: a.last_row.max(b.last_row),
            first_column: a.first_column.min(b.first_column), last_column: a.last_column.max(b.last_column),
        }).ok_or_else(|| HostError::new(1004, "Missing Range endpoint"))?;
        Ok((sheet, vec![bounds]))
    }

    fn active_selection(&mut self, cell_only: bool) -> Result<Option<Value>, HostError> {
        let selection = self
            .selection
            .as_ref()
            .ok_or_else(|| HostError::new(1004, "There is no active worksheet selection"))?;
        let worksheet = selection.worksheet;
        self.sheet(worksheet)?;
        let areas = if cell_only {
            vec![corners(
                selection.row,
                selection.column,
                selection.row,
                selection.column,
            )]
        } else {
            selection.areas.clone()
        };
        self.register_range(worksheet, areas.into(), RangeView::Cells)
    }

    fn activate_range(&mut self, worksheet: SlideId, areas: &[CellRange]) -> Result<(), HostError> {
        if self.ranges.opened_workbooks.active.is_some() {
            return Err(HostError::new(1004, "Activate requires an active worksheet"));
        }
        let (row, column) = (areas[0].first_row, areas[0].first_column);
        let sheet = self.sheet(worksheet)?;
        let (row, column) = sheet
            .merge_at(row, column)
            .map_or((row, column), |merge| (merge.first_row, merge.first_column));
        if let Some(selection) = self.selection.as_mut().filter(|selection| {
            selection.worksheet == worksheet
                && selection
                    .areas
                    .iter()
                    .any(|area| area.contains_cell(row, column))
        }) {
            selection.row = row;
            selection.column = column;
            return Ok(());
        }
        self.select_range(worksheet, areas)?;
        if let Some(selection) = self.selection.as_mut() {
            selection.row = row;
            selection.column = column;
        }
        Ok(())
    }

    fn check_range_selection(sheet: &Sheet, areas: &[CellRange]) -> Result<(), HostError> {
        if let Some(protection) = &sheet.protection {
            let allowed = protection.allowed;
            if !allowed.select_locked || !allowed.select_unlocked {
                if (!allowed.select_locked && !allowed.select_unlocked)
                    || areas.iter().copied().map(range_count).sum::<u64>() > MAX_RANGE_INSPECT_CELLS
                {
                    return Err(HostError::new(
                        1004,
                        "Worksheet protection restricts selection",
                    ));
                }
                for area in areas {
                    for row in area.first_row..=area.last_row {
                        for column in area.first_column..=area.last_column {
                            let unlocked = sheet
                                .cell(row, column)
                                .and_then(|cell| sheet.styles.get(cell.style as usize))
                                .is_some_and(|style| style.unlocked);
                            if !(if unlocked {
                                allowed.select_unlocked
                            } else {
                                allowed.select_locked
                            }) {
                                return Err(HostError::new(
                                    1004,
                                    "Worksheet protection restricts selection",
                                ));
                            }
                        }
                    }
                }
            }
        }
        Ok(())
    }

    fn select_range(&mut self, worksheet: SlideId, areas: &[CellRange]) -> Result<(), HostError> {
        if self.ranges.opened_workbooks.active.is_some() || worksheet != self.active_worksheet {
            return Err(HostError::new(1004, "Select requires an active worksheet"));
        }
        let sheet = self.sheet(worksheet)?;
        Self::check_range_selection(sheet, areas)?;
        let same_selection = self.selection.as_ref().map_or_else(
            || {
                let (column, row) = sheet.view.active_cell.unwrap_or_default();
                areas
                    == [sheet
                        .view
                        .selection
                        .unwrap_or_else(|| corners(row, column, row, column))]
            },
            |current| current.worksheet == worksheet && current.areas == areas,
        );
        if !same_selection {
            self.queue_sheet_event(
                worksheet,
                self.selection_routes.get(&worksheet).copied(),
                self.workbook_selection,
                ("Worksheet_SelectionChange", "Workbook_SheetSelectionChange"),
                areas,
            )?;
        }
        self.selection = Some(WorkbookSelection {
            goto_scroll: None,
            worksheet,
            row: areas[0].first_row,
            column: areas[0].first_column,
            areas: areas.to_vec(),
        });
        Ok(())
    }

    fn range_operands(
        &self,
        arguments: &[Value],
        method: &str,
    ) -> Result<(RangeSheet, Vec<Arc<[CellRange]>>), HostError> {
        if arguments.len() > RANGE_COMBINATION_PARAMETERS.len() {
            return Err(HostError::new(
                450,
                format!("{method} takes at most thirty Ranges"),
            ));
        }
        if arguments.len() < 2 || arguments[..2].contains(&Value::Missing) {
            return Err(HostError::new(
                449,
                format!("{method} requires Arg1 and Arg2"),
            ));
        }
        let ranges = arguments
            .iter()
            .filter(|value| **value != Value::Missing)
            .map(|value| match value {
                Value::Object(handle) => {
                    let range = self.range_query(*handle)?;
                    if range.view == RangeView::Areas {
                        return Err(HostError::new(13, format!("{method} requires Ranges")));
                    }
                    Ok((range.source, range.areas))
                }
                Value::Nothing => Err(HostError::new(91, "Object variable not set")),
                _ => Err(HostError::new(13, format!("{method} requires Ranges"))),
            })
            .collect::<Result<Vec<_>, _>>()?;
        let sheet = ranges[0].0;
        if ranges.iter().any(|(other, _)| *other != sheet) {
            return Err(HostError::new(
                1004,
                format!("{method} requires Ranges from one worksheet"),
            ));
        }
        Ok((sheet, ranges.into_iter().map(|(_, areas)| areas).collect()))
    }

    fn register_combined_range(
        &mut self,
        sheet: RangeSheet,
        areas: Vec<CellRange>,
    ) -> Result<Option<Value>, HostError> {
        if areas.is_empty() || areas.len() > MAX_RANGE_AREAS {
            return Err(HostError::new(1004, "The Range area count exceeds the execution limit"));
        }
        match sheet {
            RangeSheet::Current(sheet) => self.register_range(sheet, areas.into(), RangeView::Cells),
            RangeSheet::OpenWorkbook { book, index } => {
                self.ranges.opened_workbooks.combined_range(book, index, areas.into()).map(Some)
            }
        }
    }

    fn union(&mut self, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        let (sheet, ranges) = self.range_operands(arguments, "Union")?;
        let areas =
            self.combine_range_union(ranges.iter().flat_map(|areas| areas.iter().copied()))?;
        self.register_combined_range(sheet, areas)
    }

    fn combine_range_union(
        &mut self,
        ranges: impl IntoIterator<Item = CellRange>,
    ) -> Result<Vec<CellRange>, HostError> {
        let mut areas: Vec<CellRange> = Vec::new();
        for mut area in ranges {
            let mut index = 0;
            while index < areas.len() {
                self.range_combination_checks += 1;
                if self.range_combination_checks > MAX_RANGE_COMBINATION_CHECKS {
                    return Err(HostError::new(28, "Range union limit exceeded"));
                }
                let other = areas[index];
                let bounds = CellRange {
                    first_row: area.first_row.min(other.first_row),
                    last_row: area.last_row.max(other.last_row),
                    first_column: area.first_column.min(other.first_column),
                    last_column: area.last_column.max(other.last_column),
                };
                let overlap = area.intersection(other).map_or(0, range_count);
                if range_count(bounds) == range_count(area) + range_count(other) - overlap {
                    area = bounds;
                    areas.remove(index);
                    index = 0;
                } else {
                    index += 1;
                }
            }
            if areas.len() == MAX_RANGE_AREAS {
                return Err(HostError::new(28, "Range union area limit exceeded"));
            }
            areas.push(area);
        }
        Ok(areas)
    }

    fn intersect(&mut self, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        let (sheet, ranges) = self.range_operands(arguments, "Intersect")?;
        let mut matched = ranges[0].to_vec();
        for range in &ranges[1..] {
            let overlap = self.intersect_areas(&matched, range)?;
            if overlap.is_empty() {
                return Ok(Some(Value::Nothing));
            }
            matched = overlap;
        }
        self.register_combined_range(sheet, matched)
    }

    fn intersect_areas(&mut self, left: &[CellRange], right: &[CellRange]) -> Result<Vec<CellRange>, HostError> {
        self.range_combination_checks += left.len() * right.len();
        if self.range_combination_checks > MAX_RANGE_COMBINATION_CHECKS {
            return Err(HostError::new(28, "Range intersection limit exceeded"));
        }
        let mut overlap = Vec::new();
        for a in left {
            for b in right {
                if let Some(area) = a.intersection(*b) {
                    overlap.push(area);
                    if overlap.len() > MAX_RANGE_AREAS {
                        return Err(HostError::new(
                            28,
                            "Range intersection area limit exceeded",
                        ));
                    }
                }
            }
        }
        Ok(overlap)
    }

    fn range_axis(
        &mut self,
        worksheet: SlideId,
        area: CellRange,
        view: RangeView,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let (area, view) = range_axis_selection(area, view, arguments)?;
        self.register_range(worksheet, Arc::from([area]), view)
    }

    fn range_item(
        &mut self,
        range: &RangeObject,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let arguments = match arguments {
            [index, Value::Missing] => std::slice::from_ref(index),
            arguments => arguments,
        };
        let area = range.areas[0];
        let worksheet = range.worksheet;
        if range.view == RangeView::Cells {
            let cell = cell_range_item(area, arguments)?;
            return self.register_range(worksheet, Arc::from([cell]), RangeView::Cells);
        }
        match arguments {
            [] | [Value::Missing] | [Value::Missing, _] => {
                Err(HostError::new(449, "RowIndex is required"))
            }
            [index] => self.range_axis(worksheet, area, range.view, std::slice::from_ref(index)),
            [_, _] => Err(HostError::new(1004, "ColumnIndex requires a cell Range")),
            _ => Err(HostError::new(450, "Range.Item takes at most two arguments")),
        }
    }

    fn register_range(
        &mut self,
        worksheet: SlideId,
        areas: Arc<[CellRange]>,
        view: RangeView,
    ) -> Result<Option<Value>, HostError> {
        self.insert_range(RangeObject {
            worksheet,
            areas,
            view,
            areas_parent: None,
        })
    }

    fn insert_range(&mut self, range: RangeObject) -> Result<Option<Value>, HostError> {
        if range.areas.is_empty() || range.areas.len() > MAX_RANGE_AREAS {
            return Err(HostError::new(
                1004,
                "The Range area count exceeds the execution limit",
            ));
        }
        let key = (
            range.worksheet,
            range.view,
            range.areas_parent.map(|parent| parent.0),
            range
                .areas
                .iter()
                .map(|range| {
                    (
                        range.first_row,
                        range.first_column,
                        range.last_row,
                        range.last_column,
                    )
                })
                .collect(),
        );
        if let Some(handle) = self.ranges.by_address.get(&key) {
            return Ok(Some(Value::Object(*handle)));
        }
        if self.ranges.total_areas + range.areas.len() > MAX_RANGE_OBJECTS {
            return Err(HostError::new(
                28,
                "VBA worksheet range object limit exceeded",
            ));
        }
        let handle = ObjectHandle(self.ranges.entries.len() as u64);
        self.ranges.total_areas += range.areas.len();
        self.ranges.entries.push(range);
        self.ranges.by_address.insert(key, handle);
        Ok(Some(Value::Object(handle)))
    }

    fn range(&self, handle: ObjectHandle) -> Result<RangeObject, HostError> {
        let range = usize::try_from(handle.0)
            .ok()
            .and_then(|index| self.ranges.entries.get(index).cloned())
            .ok_or_else(|| HostError::new(91, "The worksheet range is unavailable"))?;
        self.sheet(range.worksheet)?;
        Ok(range)
    }

    fn create_data_table(
        &mut self,
        worksheet: SlideId,
        areas: &[CellRange],
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > 2 {
            return Err(HostError::new(450, "Range.Table accepts RowInput and ColumnInput"));
        }
        let [selection] = areas else {
            return Err(HostError::new(1004, "Range.Table requires a contiguous selection"));
        };
        if selection.first_row == selection.last_row || selection.first_column == selection.last_column {
            return Err(HostError::new(1004, "A data table needs headers and at least one result cell"));
        }
        if self.sheet(worksheet)?.protection.is_some() {
            return Err(HostError::new(1004, "Range.Table requires an unprotected worksheet"));
        }
        let mut input = |argument: Option<&Value>| match argument {
            None | Some(Value::Missing) => Ok(None),
            Some(value @ Value::Object(_)) => {
                let cell = self.range_endpoint(worksheet, value)?;
                if range_count(cell) != 1 {
                    return Err(HostError::new(1004, "A data table input must be a single cell"));
                }
                Ok(Some((cell.first_row, cell.first_column)))
            }
            Some(_) => Err(HostError::new(13, "Expected a Range object for a data table input")),
        };
        let row_input = input(arguments.first())?;
        let column_input = input(arguments.get(1))?;
        if row_input.is_none() && column_input.is_none() {
            return Err(HostError::new(1004, "Specify at least one data table input"));
        }
        let range = CellRange {
            first_row: selection.first_row + 1,
            first_column: selection.first_column + 1,
            ..*selection
        };
        legacy_arrays::guard_legacy_array_replacement(self.sheet(worksheet)?, &[range])?;
        let count = range_count(range);
        if count > (MAX_CELL_WRITES - self.writes) as u64 {
            return Err(HostError::new(28, "VBA data table cell limit exceeded"));
        }
        self.execute_recalculating(SheetCommand::SetDataTable {
            sheet: worksheet,
            table: ibis_doc_model::sheet::DataTable {
                range,
                row_input,
                column_input,
            },
        })?;
        self.writes += count as usize;
        Ok(Some(Value::Empty))
    }

    fn adjacent_cell(
        &self, worksheet: SlideId, row: u32, column: u32, forward: bool,
    ) -> Result<CellRange, HostError> {
        let range = |row, column| CellRange {
            first_row: row, first_column: column, last_row: row, last_column: column,
        };
        let sheet = self.sheet(worksheet)?;
        if sheet.protection.is_none() {
            let column = if forward {
                column.checked_add(1).filter(|&column| column <= MAX_COLUMN)
            } else {
                column.checked_sub(1)
            }.ok_or_else(|| HostError::new(1004, "There is no adjacent column"))?;
            return Ok(range(row, column));
        }
        let cells = sheet.cells_in_rows(0, MAX_ROW);
        let boundary = cells.partition_point(|cell| {
            let position = (cell.row, cell.column);
            if forward { position <= (row, column) } else { position < (row, column) }
        });
        let (before, after) = cells.split_at(boundary);
        let mut remaining = MAX_SPARSE_RANGE_INSPECT_CELLS;
        let mut test = |cell: &ibis_doc_model::SheetCell| -> Result<Option<CellRange>, HostError> {
            remaining = remaining.checked_sub(1)
                .ok_or_else(|| HostError::new(28, "VBA adjacent cell inspection limit exceeded"))?;
            if !sheet.styles.get(cell.style as usize).is_some_and(|style| style.unlocked) {
                return Ok(None);
            }
            remaining = remaining.checked_sub(sheet.merges.len())
                .ok_or_else(|| HostError::new(28, "VBA adjacent cell inspection limit exceeded"))?;
            let selectable = sheet.merge_at(cell.row, cell.column).is_none_or(|merge| {
                (merge.first_row, merge.first_column) == (cell.row, cell.column)
            });
            Ok(selectable.then(|| range(cell.row, cell.column)))
        };
        if forward {
            for cell in after.iter().chain(before) {
                if let Some(candidate) = test(cell)? {
                    return Ok(candidate);
                }
            }
        } else {
            for cell in before.iter().rev().chain(after.iter().rev()) {
                if let Some(candidate) = test(cell)? {
                    return Ok(candidate);
                }
            }
        }
        Err(HostError::new(1004, "There is no unlocked cell on this worksheet"))
    }

    fn range_endpoint(&mut self, worksheet: SlideId, value: &Value) -> Result<CellRange, HostError> {
        match value {
            Value::Text(address) => {
                let (sheet, areas) = self.resolve_address_part(worksheet, None, address)?;
                match areas.as_slice() {
                    [area] if sheet == worksheet => Ok(*area),
                    _ => Err(HostError::new(1004, "Expected one range on the receiving worksheet")),
                }
            }
            Value::Object(handle) => {
                let range = self.range(*handle)?;
                if range.worksheet != worksheet
                    || range.view == RangeView::Areas
                    || range.areas.len() != 1
                {
                    return Err(HostError::new(
                        1004,
                        "Range endpoints must be on the active worksheet",
                    ));
                }
                Ok(range.areas[0])
            }
            _ => Err(HostError::new(
                13,
                "Expected a range address or a Range object",
            )),
        }
    }

    fn find_in_range(
        &mut self,
        handle: ObjectHandle,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let range = self.range_query(handle)?;
        let source = range.source;
        let area = range.areas[0];
        let (search, after, reverse) = if name == "find" {
            if arguments.len() > FIND_PARAMETERS.len() {
                return Err(HostError::new(450, "Too many Range.Find arguments"));
            }
            let text = match arguments.first() {
                Some(Value::Text(text)) => text.clone(),
                Some(Value::Boolean(value)) => if *value { "TRUE" } else { "FALSE" }.into(),
                Some(Value::Error(number)) => CELL_ERRORS
                    .iter()
                    .find(|(_, code, _)| code == number)
                    .map(|(_, _, error)| error.to_string())
                    .ok_or_else(|| HostError::new(13, "Invalid Range.Find error value"))?,
                Some(Value::Missing) | None => return Err(HostError::new(449, "What is required")),
                Some(value) => value
                    .worksheet_number()
                    .map(|number| number.to_string())
                    .ok_or_else(|| HostError::new(13, "Invalid Range.Find search value"))?,
            };
            if text.len() > 1024 {
                return Err(HostError::new(5, "Range.Find search text is too long"));
            }
            let previous = self.ranges.search_options.get();
            let look_in = match range_geometry_argument(arguments.get(2))? {
                None => previous.look_in.unwrap_or(FindLookIn::Formulas),
                Some(-4123) => FindLookIn::Formulas,
                Some(-4163) => FindLookIn::Values,
                Some(-4144) => FindLookIn::Notes,
                Some(-4184) => FindLookIn::Threads,
                _ => return Err(HostError::new(1004, "Unsupported Range.Find LookIn")),
            };
            let whole = match range_geometry_argument(arguments.get(3))? {
                None => previous.whole,
                Some(1) => true,
                Some(2) => false,
                _ => return Err(HostError::new(1004, "Invalid Range.Find LookAt")),
            };
            let by_columns = match range_geometry_argument(arguments.get(4))? {
                None => previous.by_columns,
                Some(1) => false,
                Some(2) => true,
                _ => return Err(HostError::new(1004, "Invalid Range.Find SearchOrder")),
            };
            let reverse = match range_geometry_argument(arguments.get(5))? {
                None | Some(1) => false,
                Some(2) => true,
                _ => return Err(HostError::new(1004, "Invalid Range.Find SearchDirection")),
            };
            let use_format = address_flag(arguments.get(8), false)?;
            let format = (use_format && !self.ranges.find_format.is_empty())
                .then(|| self.ranges.find_format.clone());
            let case_sensitive = address_flag(arguments.get(6), false)?;
            let match_byte = address_flag(arguments.get(7), previous.match_byte)?;
            (
                RangeSearch {
                    text,
                    options: RangeSearchOptions {
                        look_in: Some(look_in),
                        whole,
                        by_columns,
                        match_byte,
                    },
                    case_sensitive,
                    format,
                },
                arguments.get(1),
                reverse,
            )
        } else {
            if arguments.len() > 1 {
                return Err(HostError::new(
                    450,
                    "Expected at most one Range.Find continuation argument",
                ));
            }
            let Some(search) = self.ranges.last_find.clone() else {
                return Ok(Some(Value::Nothing));
            };
            (search, arguments.first(), name == "findprevious")
        };
        let (start_area, row, column) = match after {
            None | Some(Value::Missing) => (0, area.first_row, area.first_column),
            Some(Value::Object(handle)) => {
                let after = self.range_query(*handle)?;
                let [cell] = after.areas.as_ref() else {
                    return Err(HostError::new(
                        1004,
                        "After must be a single cell in the search range",
                    ));
                };
                if after.source != source
                    || after.view != RangeView::Cells
                    || range_count(*cell) != 1
                {
                    return Err(HostError::new(
                        1004,
                        "After must be a single cell in the search range",
                    ));
                }
                // Excel resolves an explicit After in overlapping areas to its last occurrence.
                let index = range.areas.iter().rposition(|area| area.contains_cell(cell.first_row, cell.first_column)).ok_or_else(|| {
                    let code = if range.areas.len() == 1 { 1004 } else { 13 };
                    HostError::new(code, "After must be a single cell in the search range")
                })?;
                (index, cell.first_row, cell.first_column)
            }
            _ => return Err(HostError::new(13, "After requires a Range")),
        };
        let key = |row, column| {
            if search.options.by_columns {
                (column, row)
            } else {
                (row, column)
            }
        };
        let (first, second) = key(row, column);
        let start = (start_area, first, second);
        use ibis_calc::functions::WorksheetSearchPattern;
        let compile = if search.options.match_byte {
            WorksheetSearchPattern::new
        } else {
            WorksheetSearchPattern::new_ignoring_width
        };
        let pattern = compile(&search.text, search.options.whole, search.case_sensitive);
        let mut work = self.find_work;
        let mut matched = None;
        let mut best_rank = None;
        let sheet = range.sheet;
        let format_only = search.text.is_empty() && search.format.is_some();
        let format_cost = search
            .format
            .as_ref()
            .map_or(0, |format| format.inspection_cost());
        let fallback_style = CellStyle::default();
        let default_style = range.default_style.unwrap_or(&fallback_style);
        let default_font = default_style
            .font
            .as_deref()
            .or_else(|| sheet.styles.first().and_then(|style| style.font.as_deref()))
            .unwrap_or("游ゴシック");
        let first_row = range.areas.iter().map(|area| area.first_row).min().unwrap();
        let last_row = range.areas.iter().map(|area| area.last_row).max().unwrap();
        let candidates: Box<dyn Iterator<Item = _>> = match search.options.look_in.unwrap_or(FindLookIn::Formulas) {
            FindLookIn::Notes => Box::new(
                sheet
                    .comments
                    .iter()
                    .map(|note| (note.row, note.column, note.text.as_str(), false)),
            ),
            FindLookIn::Threads => Box::new(sheet.threads.iter().flat_map(|thread| {
                thread
                    .posts
                    .iter()
                    .map(|post| (thread.row, thread.column, post.text.as_str(), false))
            })),
            FindLookIn::Formulas | FindLookIn::Values => Box::new(
                sheet
                    .cells_in_rows(first_row, last_row)
                    .iter()
                    .filter_map(|cell| {
                        let (text, formula_prefix) = match cell.formula.as_deref() {
                            Some(formula) if search.options.look_in == Some(FindLookIn::Formulas) => {
                                (formula, true)
                            }
                            Some(_) => (cell.text.as_str(), false),
                            None if format_only || !cell.value.is_empty() => {
                                (cell.text.as_str(), false)
                            }
                            None => return None,
                        };
                        Some((cell.row, cell.column, text, formula_prefix))
                    }),
            ),
        };
        for (row, column, content, formula_prefix) in candidates {
            work = work.saturating_sub(range.areas.len());
            if work == 0 {
                break;
            }
            let (first, second) = key(row, column);
            let rank = range.areas.iter().enumerate()
                .filter(|(_, area)| area.contains_cell(row, column))
                .map(|(index, _)| {
                    let candidate = (index, first, second);
                    if reverse {
                        (candidate >= start, usize::MAX - index, u32::MAX - first, u32::MAX - second)
                    } else {
                        (candidate <= start, index, first, second)
                    }
                })
                .min();
            let Some(rank) = rank else { continue };
            if best_rank.is_some_and(|best| best <= rank) {
                continue;
            }
            if let Some(format) = &search.format {
                work = work.saturating_sub(format_cost);
                if work == 0 {
                    break;
                }
                let style = sheet
                    .cell(row, column)
                    .and_then(|cell| sheet.styles.get(cell.style as usize))
                    .unwrap_or(default_style);
                if !format.matches(style, default_font) {
                    continue;
                }
            }
            let length = content.len() + usize::from(formula_prefix);
            work = work.saturating_sub(length.saturating_mul(search.text.len().max(1)));
            if work == 0 {
                break;
            }
            let matched_text = if format_only {
                true
            } else if formula_prefix {
                pattern.matches(&format!("={content}"))
            } else {
                pattern.matches(content)
            };
            if matched_text {
                best_rank = Some(rank);
                matched = Some(CellRange {
                    first_row: row,
                    last_row: row,
                    first_column: column,
                    last_column: column,
                });
            }
        }
        self.find_work = work;
        if work == 0 {
            return Err(HostError::new(28, "VBA Find inspection limit exceeded"));
        }
        if name == "find" {
            self.ranges.search_options.set(search.options);
            self.ranges.last_find = Some(search);
        }
        match matched {
            Some(cell) => self.register_combined_range(source, vec![cell]),
            None => Ok(Some(Value::Nothing)),
        }
    }

    fn special_cells(
        &mut self,
        handle: ObjectHandle,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let mut checks = self.range_combination_checks;
        let range = self.range_query(handle)?;
        let source = range.source;
        let areas = Self::special_cell_areas(range.sheet, &range.areas, arguments, &mut checks)?;
        self.range_combination_checks = checks;
        if areas.is_empty() {
            return Err(HostError::new(1004, "No cells were found"));
        }
        self.register_combined_range(source, areas)
    }

    fn special_cell_areas(
        sheet: &ibis_doc_model::Sheet,
        areas: &[CellRange],
        arguments: &[Value],
        checks: &mut usize,
    ) -> Result<Vec<CellRange>, HostError> {
        if arguments.len() > 2 {
            return Err(HostError::new(
                450,
                "SpecialCells takes at most two arguments",
            ));
        }
        let kind = range_geometry_argument(arguments.first())?
            .ok_or_else(|| HostError::new(449, "SpecialCells requires Type"))?;
        let types = if matches!(kind, 2 | -4123) {
            let types = range_geometry_argument(arguments.get(1))?.unwrap_or(23);
            if types <= 0 || types & !23 != 0 {
                return Err(HostError::new(1004, "Invalid SpecialCells value filter"));
            }
            types
        } else {
            23
        };
        let used = sheet.used_range();
        if kind == 11 {
            let last = CellRange {
                first_row: used.last_row,
                last_row: used.last_row,
                first_column: used.last_column,
                last_column: used.last_column,
            };
            return Ok(vec![last]);
        }
        let mut search = areas.to_vec();
        if let [single] = search.as_mut_slice()
            && range_count(*single) == 1
        {
            *single = match kind {
                12 => *single,
                -4175 | -4174 => corners(0, 0, MAX_ROW, MAX_COLUMN),
                _ => used,
            };
        }
        if kind == 4 {
            for area in &mut search {
                area.last_row = area.last_row.min(used.last_row);
                area.last_column = area.last_column.min(used.last_column);
            }
            search.retain(|area| {
                area.first_row <= area.last_row && area.first_column <= area.last_column
            });
            if search.iter().copied().map(range_count).sum::<u64>() > MAX_RANGE_INSPECT_CELLS {
                return Err(HostError::new(
                    28,
                    "SpecialCells blank inspection limit exceeded",
                ));
            }
        }
        let contains = |row, column| search.iter().any(|area| area.contains_cell(row, column));
        if matches!(kind, -4175..=-4172) {
            let anchor = areas[0];
            let contains_anchor =
                |area: &CellRange| area.contains_cell(anchor.first_row, anchor.first_column);
            let mut remaining = MAX_RANGE_COMBINATION_CHECKS.saturating_sub(*checks);
            if kind == -4173 {
                for group in &sheet.conditional {
                    remaining = remaining.checked_sub(group.ranges.len())
                        .ok_or_else(|| HostError::new(28, "SpecialCells rule inspection limit exceeded"))?;
                }
                // SameFormatConditions returns the rule's complete AppliesTo range.
                let group = sheet.conditional.iter()
                    .filter(|group| !group.rules.is_empty() && group.ranges.iter().any(contains_anchor))
                    .max_by_key(|group| group.ranges.iter()
                        .map(|r| (r.first_row, r.first_column)).min());
                let areas = match group {
                    Some(rule) => crate::goto_special::merge_overlapping_with_budget(rule.ranges.clone(), Some(&mut remaining))
                        .ok_or_else(|| HostError::new(28, "SpecialCells rule intersection limit exceeded"))?,
                    None => Vec::new(),
                };
                *checks = MAX_RANGE_COMBINATION_CHECKS - remaining;
                return Ok(areas);
            }
            let sources: Vec<CellRange> = if kind == -4172 {
                sheet.conditional.iter().flat_map(|group| group.ranges.iter().copied()).take(remaining + 1).collect()
            } else {
                let anchor = sheet
                    .validations
                    .iter()
                    .find(|rule| rule.ranges.iter().any(contains_anchor));
                sheet.validations.iter()
                    .filter(|rule| kind == -4174 || anchor.is_some_and(|anchor| anchor.same_criteria(rule)))
                    .flat_map(|rule| rule.ranges.iter().copied()).take(remaining + 1).collect()
            };
            let mut areas = Vec::new();
            for target in search {
                remaining = remaining.checked_sub(sources.len())
                    .ok_or_else(|| HostError::new(28, "Range intersection limit exceeded"))?;
                let clips = sources.iter().filter_map(|rule| rule.intersection(target)).collect();
                areas.extend(crate::goto_special::merge_overlapping_with_budget(clips, Some(&mut remaining))
                    .ok_or_else(|| HostError::new(28, "SpecialCells rule intersection limit exceeded"))?);
                if areas.len() > MAX_RANGE_AREAS {
                    return Err(HostError::new(28, "SpecialCells area limit exceeded"));
                }
            }
            *checks = MAX_RANGE_COMBINATION_CHECKS - remaining;
            return Ok(areas);
        }
        if kind == 12 {
            let mut areas = Vec::new();
            for area in &search {
                let rows = visible_intervals(area.first_row, area.last_row, |row| {
                    sheet.is_row_hidden(row)
                });
                let columns = visible_intervals(area.first_column, area.last_column, |column| {
                    sheet.columns.get(column as usize) == Some(&0)
                });
                if rows.len() * columns.len() > MAX_RANGE_AREAS - areas.len() {
                    return Err(HostError::new(28, "SpecialCells area limit exceeded"));
                }
                for &(first_row, last_row) in &rows {
                    for &(first_column, last_column) in &columns {
                        areas.push(CellRange {
                            first_row,
                            last_row,
                            first_column,
                            last_column,
                        });
                    }
                }
            }
            return Ok(areas);
        }
        let legacy_cells = if matches!(kind, 2 | -4123 | 4) {
            legacy_arrays::selected_legacy_cells(sheet, &search)?
        } else {
            Default::default()
        };
        let coordinates: Box<dyn Iterator<Item = (u32, u32)>> = match kind {
            -4144 => Box::new(
                sheet
                    .comments
                    .iter()
                    .filter(|note| contains(note.row, note.column))
                    .map(|note| (note.row, note.column)),
            ),
            2 | -4123 => Box::new(
                sheet
                    .cells
                    .iter()
                    .filter(|cell| {
                        let mask = match cell.value {
                            CellValue::Number(_) => 1,
                            CellValue::Text(_) => 2,
                            CellValue::Bool(_) => 4,
                            CellValue::Error(_) => 16,
                            CellValue::Empty => 0,
                        };
                        let formula = cell.formula.is_some()
                            || legacy_cells.contains(&(cell.row, cell.column));
                        formula == (kind == -4123) && types & mask != 0
                            && contains(cell.row, cell.column)
                    })
                    .map(|cell| (cell.row, cell.column)),
            ),
            4 => Box::new(range_cells(&search).filter(|&(row, column)| {
                !legacy_cells.contains(&(row, column))
                    && sheet.cell(row, column)
                    .is_none_or(|cell| cell.formula.is_none() && cell.value.is_empty())
                    && sheet
                        .merge_at(row, column)
                        .is_none_or(|area| area.first_row == row && area.first_column == column)
            })),
            _ => return Err(HostError::new(1004, "Unsupported SpecialCells type")),
        };
        let coordinates: Vec<_> = coordinates
            .take(MAX_RANGE_INSPECT_CELLS as usize + 1)
            .collect();
        if coordinates.len() > MAX_RANGE_INSPECT_CELLS as usize {
            return Err(HostError::new(28, "SpecialCells result limit exceeded"));
        }
        Ok(ibis_doc_model::sheet::ranges_from_cells(coordinates))
    }

    fn clear_range_annotations(
        &mut self,
        worksheet: SlideId,
        areas: &[CellRange],
        member: &str,
    ) -> Result<(), HostError> {
        let sheet = self.sheet(worksheet)?;
        let clear_comments = member == "clearcomments";
        let notes = member != "clearhyperlinks";
        let entries = if notes {
            sheet
                .comments
                .len()
                .saturating_add(if clear_comments { sheet.threads.len() } else { 0 })
        } else {
            sheet.hyperlinks.len()
        };
        if entries.saturating_mul(areas.len()) > MAX_RANGE_COMBINATION_CHECKS {
            return Err(HostError::new(
                28,
                "VBA annotation clear exceeds the range limit",
            ));
        }
        let mut commands = Vec::new();
        if notes {
            let has_notes = sheet.comments.iter().any(|note| {
                areas
                    .iter()
                    .any(|area| area.contains_cell(note.row, note.column))
            });
            let has_threads = clear_comments && sheet.threads.iter().any(|thread| {
                areas
                    .iter()
                    .any(|area| area.contains_cell(thread.row, thread.column))
            });
            if !has_notes && !has_threads {
                return Ok(());
            }
            if sheet
                .protection
                .as_ref()
                .is_some_and(|protection| !protection.allowed.objects)
            {
                return Err(HostError::new(
                    1004,
                    "Worksheet protection restricts annotation editing",
                ));
            }
            if has_notes {
                commands.push(Command::Sheet(SheetCommand::ClearNotes {
                    sheet: worksheet,
                    ranges: areas.to_vec(),
                }));
            }
            if has_threads {
                commands.push(Command::Sheet(SheetCommand::ClearThreadedComments {
                    sheet: worksheet,
                    ranges: areas.to_vec(),
                }));
            }
        } else {
            let mut intersections = sheet
                .hyperlinks
                .iter()
                .flat_map(|link| {
                    areas
                        .iter()
                        .filter_map(|area| link.range.intersection(*area))
                })
                .peekable();
            if intersections.peek().is_none() {
                return Ok(());
            }
            if sheet.protection.is_some() {
                let mut inspected = 0;
                for intersection in intersections {
                    inspected += range_count(intersection);
                    if inspected > MAX_RANGE_INSPECT_CELLS {
                        return Err(HostError::new(
                            28,
                            "VBA hyperlink clear exceeds the range limit",
                        ));
                    }
                    for (row, column) in range_cells(&[intersection]) {
                        ensure_writable(sheet, row, column)?;
                    }
                }
            }
            commands.push(Command::Sheet(SheetCommand::ClearHyperlinks {
                sheet: worksheet,
                ranges: areas.to_vec(),
            }));
        }
        self.staged
            .execute(commands.clone())
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.extend(commands);
        if notes {
            self.invalidate_range_notes(worksheet, areas);
        }
        Ok(())
    }

    fn clear_range(
        &mut self,
        worksheet: SlideId,
        areas: &[CellRange],
        contents_only: bool,
    ) -> Result<(), HostError> {
        let sheet = self.sheet(worksheet)?;
        let edits = self.clear_range_edits(sheet, areas)?;
        let additional = if contents_only {
            Vec::new()
        } else {
            self.check_format_count(worksheet, edits.len() as u64)?;
            Self::clear_range_metadata(sheet, worksheet, areas)?
        };
        self.apply_cell_edits(worksheet, Some(areas), edits, 0, additional)?;
        if !contents_only {
            self.invalidate_range_notes(worksheet, areas);
        }
        Ok(())
    }

    fn cut_to_range(
        &mut self,
        worksheet: SlideId,
        areas: &[CellRange],
        destination: Option<&Value>,
    ) -> Result<(), HostError> {
        let [source] = areas else {
            return Err(HostError::new(
                1004,
                "Range.Cut requires contiguous source cells",
            ));
        };
        let sheet = self.sheet(worksheet)?;
        let source = crate::clipboard::cut_range(sheet, *source)
            .ok_or_else(|| HostError::new(1004, "Cannot cut part of a spilled array"))?;
        let destination = match destination {
            Some(Value::Object(handle)) => self.range(*handle)?,
            Some(Value::Nothing) => return Err(HostError::new(91, "Object variable not set")),
            None | Some(Value::Missing) => {
                if range_count(source) > MAX_CELL_WRITES as u64 {
                    return Err(HostError::new(28, "VBA cut range limit exceeded"));
                }
                self.clipboard = Some(range_clipboard::RangeClipboard::Cut {
                    sheet: worksheet,
                    range: source,
                    content_id: sheet.cells.content_id(),
                });
                return Ok(());
            }
            _ => return Err(HostError::new(13, "Range.Cut requires a Range destination")),
        };
        self.move_cut_range(worksheet, source, &destination)
    }

    fn move_cut_range(
        &mut self,
        worksheet: SlideId,
        source: CellRange,
        destination: &RangeObject,
    ) -> Result<(), HostError> {
        let [target] = destination.areas.as_ref() else {
            return Err(HostError::new(
                1004,
                "Range.Cut requires a contiguous destination",
            ));
        };
        if destination.worksheet != worksheet || destination.view == RangeView::Areas {
            return Err(HostError::new(
                1004,
                "Range.Cut requires a Destination in this worksheet",
            ));
        }
        let sheet = self.sheet(worksheet)?;
        let to = cut_move_target(source, target.first_row, target.first_column)?;
        if source == to {
            return Ok(());
        }
        if range_count(*target) != 1 && *target != to {
            return Err(HostError::new(
                1004,
                "The source and destination must have the same dimensions",
            ));
        }
        let writes = validate_cut_move(sheet, source, to, MAX_CELL_WRITES - self.writes)?;
        if sheet.threads.iter().any(|thread| {
            source.contains_cell(thread.row, thread.column) || to.contains_cell(thread.row, thread.column)
        }) {
            let package = self.ranges.workbook_source.as_ref().ok_or_else(|| {
                HostError::new(1004, "Threaded comment moves require the original workbook package")
            })?;
            let mut updated = sheet.clone();
            updated.move_cell_annotations(source, to)
                .map_err(|error| HostError::new(1004, error.to_string()))?;
            package.verify_threaded_comment_update(worksheet, &updated.threads, &updated.comments, &updated)
                .map_err(|error| HostError::new(1004, error.to_string()))?;
        }
        let command = Command::Sheet(SheetCommand::MoveCells {
            sheet: worksheet,
            from: source,
            row: to.first_row,
            column: to.first_column,
        });
        self.apply_cell_edits(worksheet, Some(&[source, to]), Vec::new(), 0, vec![command])?;
        self.writes += writes;
        Ok(())
    }

    fn merge_cells(
        &mut self,
        worksheet: SlideId,
        areas: &[CellRange],
        across: bool,
    ) -> Result<(), HostError> {
        let (commands, affected, count) = self.merge_plan(self.sheet(worksheet)?, worksheet, areas, across)?;
        if commands.is_empty() {
            return Ok(());
        }
        if affected.is_empty() {
            self.staged
                .execute(commands.clone())
                .map_err(|error| HostError::new(1004, error.to_string()))?;
            self.commands.extend(commands);
        } else {
            self.apply_cell_edits(worksheet, Some(&affected), Vec::new(), 0, commands)?;
        }
        self.writes += count;
        Ok(())
    }

    fn merge_plan(
        &self, sheet: &Sheet, worksheet: SlideId, areas: &[CellRange], across: bool,
    ) -> Result<(Vec<Command>, Vec<CellRange>, usize), HostError> {
        let count: u64 = areas.iter().copied().map(range_count).sum();
        if count > (MAX_CELL_WRITES - self.writes) as u64 {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        if sheet.protection.is_some() {
            return Err(HostError::new(
                1004,
                "Merges cannot be changed on a protected worksheet",
            ));
        }
        let targets: Vec<_> = if across {
            areas
                .iter()
                .filter(|area| area.first_column < area.last_column)
                .flat_map(|area| {
                    (area.first_row..=area.last_row).map(|row| CellRange {
                        first_row: row,
                        last_row: row,
                        ..*area
                    })
                })
                .collect()
        } else {
            areas
                .iter()
                .copied()
                .filter(|area| range_count(*area) > 1)
                .collect()
        };
        if targets.len().saturating_mul(sheet.merges.len()) > MAX_RANGE_COMBINATION_CHECKS
            || targets.len().saturating_mul(targets.len()) > MAX_RANGE_COMBINATION_CHECKS
        {
            return Err(HostError::new(28, "VBA merge inspection limit exceeded"));
        }
        legacy_arrays::guard_legacy_array_edit(sheet, &targets)?;
        let mut affected = Vec::new();
        let mut commands = Vec::with_capacity(targets.len());
        for (index, &area) in targets.iter().enumerate() {
            if targets[..index].contains(&area) || sheet.merges.contains(&area) {
                continue;
            }
            if targets[..index]
                .iter()
                .any(|target| target.intersection(area).is_some())
                || sheet.merges.iter().any(|merged| {
                    merged
                        .intersection(area)
                        .is_some_and(|overlap| overlap != *merged)
                })
            {
                return Err(HostError::new(
                    1004,
                    "Cannot merge part of another merged range",
                ));
            }
            let discards_contents = range_cells(&[area]).skip(1).any(|(row, column)| {
                sheet
                    .cell(row, column)
                    .is_some_and(|cell| !cell.value.is_empty() || cell.formula.is_some())
            });
            if discards_contents {
                if self.display_alerts {
                    return Err(HostError::new(
                        1004,
                        "Merging nonblank cells requires confirmation or Application.DisplayAlerts = False",
                    ));
                }
                affected.push(area);
            }
            commands.push(Command::Sheet(SheetCommand::Merge {
                sheet: worksheet,
                range: area,
                center: false,
            }));
        }
        Ok((commands, affected, count as usize))
    }

    fn unmerge_cells(&mut self, worksheet: SlideId, areas: &[CellRange]) -> Result<(), HostError> {
        let commands = self.unmerge_plan(self.sheet(worksheet)?, worksheet, areas)?;
        if !commands.is_empty() {
            self.staged
                .execute(commands.clone())
                .map_err(|error| HostError::new(1004, error.to_string()))?;
            self.writes += commands.len();
            self.commands.extend(commands);
        }
        Ok(())
    }

    fn unmerge_plan(
        &self, sheet: &Sheet, worksheet: SlideId, areas: &[CellRange],
    ) -> Result<Vec<Command>, HostError> {
        if sheet.protection.is_some() {
            return Err(HostError::new(
                1004,
                "Merges cannot be changed on a protected worksheet",
            ));
        }
        if areas.len().saturating_mul(sheet.merges.len()) > MAX_RANGE_COMBINATION_CHECKS {
            return Err(HostError::new(28, "VBA merge inspection limit exceeded"));
        }
        let commands: Vec<_> = sheet
            .merges
            .iter()
            .copied()
            .filter(|merged| {
                areas
                    .iter()
                    .any(|area| merged.intersection(*area).is_some())
            })
            .take(MAX_CELL_WRITES + 1)
            .map(|range| {
                Command::Sheet(SheetCommand::Unmerge {
                    sheet: worksheet,
                    range,
                })
            })
            .collect();
        if commands.len() > MAX_CELL_WRITES - self.writes {
            return Err(HostError::new(28, "VBA merge edit limit exceeded"));
        }
        Ok(commands)
    }

    fn clear_range_metadata(
        sheet: &Sheet,
        worksheet: SlideId,
        areas: &[CellRange],
    ) -> Result<Vec<Command>, HostError> {
        let entry_count = sheet
            .cells
            .len()
            .saturating_add(sheet.hyperlinks.len())
            .saturating_add(sheet.comments.len())
            .saturating_add(sheet.threads.len())
            .saturating_add(
                sheet
                    .validations
                    .iter()
                    .map(|rule| rule.ranges.len())
                    .sum::<usize>(),
            );
        if entry_count.saturating_mul(areas.len()) > MAX_RANGE_COMBINATION_CHECKS {
            return Err(HostError::new(
                28,
                "VBA clear range inspection limit exceeded",
            ));
        }
        let contains = |row, column| areas.iter().any(|area| area.contains_cell(row, column));
        let intersects =
            |range: &CellRange| areas.iter().any(|area| range.intersection(*area).is_some());
        let notes = sheet
            .comments
            .iter()
            .any(|note| contains(note.row, note.column));
        let threads = sheet
            .threads
            .iter()
            .any(|thread| contains(thread.row, thread.column));
        let validations = sheet
            .validations
            .iter()
            .flat_map(|rule| &rule.ranges)
            .any(intersects);
        if let Some(protection) = &sheet.protection
            && (validations || (notes || threads) && !protection.allowed.objects)
        {
            return Err(HostError::new(
                1004,
                "Worksheet protection restricts clearing cell metadata",
            ));
        }
        let mut commands = Self::clear_formats_for_sheet(sheet, worksheet, areas)?;
        if notes {
            commands.push(Command::Sheet(SheetCommand::ClearNotes {
                sheet: worksheet,
                ranges: areas.to_vec(),
            }));
        }
        if threads {
            commands.push(Command::Sheet(SheetCommand::ClearThreadedComments {
                sheet: worksheet,
                ranges: areas.to_vec(),
            }));
        }
        if sheet.hyperlinks.iter().any(|link| intersects(&link.range)) {
            commands.push(Command::Sheet(SheetCommand::ClearHyperlinks {
                sheet: worksheet,
                ranges: areas.to_vec(),
            }));
        }
        if validations {
            commands.push(Command::Sheet(SheetCommand::SetValidation {
                sheet: worksheet,
                ranges: areas.to_vec(),
                rule: None,
            }));
        }
        Ok(commands)
    }

    fn clear_range_edits(
        &self,
        sheet: &Sheet,
        areas: &[CellRange],
    ) -> Result<Vec<CellEdit>, HostError> {
        let remaining = MAX_CELL_WRITES - self.writes;
        legacy_arrays::guard_legacy_array_replacement(sheet, areas)?;
        // Excel clears a merged area only when the range covers all of it.
        if sheet.merges.len().saturating_mul(areas.len()) > MAX_RANGE_COMBINATION_CHECKS {
            return Err(HostError::new(28, "VBA clear range inspection limit exceeded"));
        }
        let covered = |merge: CellRange| areas.iter().any(|area| area.intersection(merge) == Some(merge));
        if sheet.merges.iter().any(|&merge| {
            range_count(merge) > 1
                && areas.iter().any(|area| area.intersection(merge).is_some())
                && !covered(merge)
        }) {
            return Err(HostError::new(1004, "Cannot change part of a merged cell"));
        }
        let hidden_by_merge = |row: u32, column: u32| {
            sheet
                .merge_at(row, column)
                .is_some_and(|merge| (row, column) != (merge.first_row, merge.first_column))
        };
        if areas.iter().copied().map(range_count).sum::<u64>() <= remaining as u64 {
            return range_cells(areas)
                .filter_map(|(row, column)| {
                    // Skipping merged children must not bypass sheet protection.
                    if hidden_by_merge(row, column) {
                        return ensure_unlocked(sheet, row, column).err().map(Err);
                    }
                    Some(ensure_writable_non_array(sheet, row, column).map(|()| CellEdit {
                        row,
                        column,
                        input: CellInput::Clear,
                    }))
                })
                .collect();
        }
        // Large unprotected ranges often cover only a few stored cells. Inspect
        // those cells without materializing all the empty rows and columns.
        if sheet.protection.is_some() {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        let merge_and_spill_count = sheet.merges.len().saturating_add(sheet.spills.len());
        if merge_and_spill_count.saturating_mul(areas.len()) > MAX_RANGE_COMBINATION_CHECKS {
            return Err(HostError::new(
                28,
                "VBA clear range inspection limit exceeded",
            ));
        }
        if sheet
            .spills
            .values()
            .any(|target| {
                range_count(*target) > 1
                    && areas
                        .iter()
                        .any(|area| target.intersection(*area).is_some())
            })
        {
            return Err(HostError::new(
                1004,
                "The write intersects merged or spilled cells",
            ));
        }

        let mut inspected = 0;
        let arrays: Vec<_> = sheet.legacy_array_regions.values().copied()
            .filter(|&group| areas.iter().any(|area| area.intersection(group) == Some(group)))
            .collect();
        if arrays.iter().copied().map(range_count).sum::<u64>() > remaining as u64 {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        let mut coordinates: BTreeSet<_> = range_cells(&arrays).collect();
        for area in areas {
            let cells = sheet.cells_in_rows(area.first_row, area.last_row);
            inspected += cells.len();
            if inspected > MAX_RANGE_COMBINATION_CHECKS {
                return Err(HostError::new(
                    28,
                    "VBA clear range inspection limit exceeded",
                ));
            }
            for cell in cells {
                if (cell.formula.is_some() || !cell.value.is_empty())
                    && area.contains_cell(cell.row, cell.column)
                    && !hidden_by_merge(cell.row, cell.column)
                {
                    coordinates.insert((cell.row, cell.column));
                    if coordinates.len() > remaining {
                        return Err(HostError::new(28, "VBA cell write limit exceeded"));
                    }
                }
            }
        }
        Ok(coordinates
            .into_iter()
            .map(|(row, column)| CellEdit {
                row,
                column,
                input: CellInput::Clear,
            })
            .collect())
    }

    fn write_range(
        &mut self,
        worksheet: SlideId,
        areas: &[CellRange],
        mut input_at: impl FnMut(CellRange, u32, u32, &str) -> Result<(CellInput, Option<&'static str>), HostError>,
    ) -> Result<(), HostError> {
        let count = areas.iter().map(|&area| range_count(area)).sum::<u64>();
        if count > (MAX_CELL_WRITES - self.writes) as u64 {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        let sheet = self.sheet(worksheet)?;
        legacy_arrays::guard_legacy_array_replacement(sheet, areas)?;
        let default_format = self
            .staged
            .presentation()
            .workbook
            .as_ref()
            .and_then(|book| book.default_style.as_ref())
            .map_or("General", |style| style.number_format.as_str());
        let mut edits = Vec::with_capacity(count as usize);
        let mut formats: BTreeMap<_, Vec<_>> = BTreeMap::new();
        let mut text_bytes = 0usize;
        let mut incomplete = None;
        let cells = areas.iter().flat_map(|area| {
            range_cells(std::slice::from_ref(area)).map(move |(row, column)| (*area, row, column))
        });
        for (area, row, column) in cells {
            ensure_writable_non_array(sheet, row, column)?;
            let format = sheet
                .cell(row, column)
                .and_then(|cell| sheet.styles.get(cell.style as usize))
                .map_or(default_format, |style| style.number_format.as_str());
            let (input, auto_format) = match input_at(area, row, column, format) {
                // A malformed formula string within a Value array stops the
                // assignment after preceding cells, without a Change event.
                Err(error) if error.number == 7 && !edits.is_empty() => {
                    incomplete = Some(error);
                    break;
                }
                result => result?,
            };
            if let Some(format) = auto_format {
                formats.entry(format).or_default().push((row, column));
            }
            if let CellInput::Value(CellValue::Text(text)) | CellInput::Formula(text) = &input {
                text_bytes = text_bytes.saturating_add(text.len());
                if text_bytes > MAX_CELL_TEXT_BYTES - self.text_bytes {
                    return Err(HostError::new(14, "VBA cell text budget exceeded"));
                }
            }
            edits.push(CellEdit { row, column, input });
        }
        let formatting = formats
            .into_iter()
            .map(|(format, cells)| {
                Command::Sheet(SheetCommand::SetFormat {
                    sheet: worksheet,
                    ranges: ibis_doc_model::sheet::ranges_from_cells(cells),
                    change: StyleChange::NumberFormat(format.into()),
                })
            })
            .collect();
        let event_targets = incomplete.is_none().then_some(areas);
        self.apply_cell_edits(worksheet, event_targets, edits, text_bytes, formatting)?;
        incomplete.map_or(Ok(()), Err)
    }

    fn apply_cell_edits(
        &mut self,
        worksheet: SlideId,
        event_targets: Option<&[CellRange]>,
        edits: Vec<CellEdit>,
        text_bytes: usize,
        additional: Vec<Command>,
    ) -> Result<(), HostError> {
        self.apply_cell_edits_with_targets(
            worksheet,
            event_targets.map(CellChangeTargets::Together),
            edits,
            text_bytes,
            additional,
        )
    }

    fn apply_cell_edits_with_targets(
        &mut self,
        worksheet: SlideId,
        event_targets: Option<CellChangeTargets<'_>>,
        edits: Vec<CellEdit>,
        text_bytes: usize,
        additional: Vec<Command>,
    ) -> Result<(), HostError> {
        let event_targets = event_targets.filter(|_| *self.events_enabled);
        if let Some(targets) = event_targets
            && (self.application_events || self.workbook_change || self.change_routes.contains_key(&worksheet))
        {
            for areas in targets.events() {
                self.register_range(worksheet, Arc::from(areas), RangeView::Cells)?;
            }
        }
        let count = edits.len();
        let mut commands = Vec::with_capacity(1 + additional.len());
        if !edits.is_empty() {
            commands.push(Command::Sheet(SheetCommand::SetCells {
                sheet: worksheet,
                edits,
            }));
        }
        commands.extend(additional);
        let changes_first = changes_before_calculation(&commands);
        if !self.staged.presentation().workbook.as_ref().is_some_and(|book| book.calc_mode == CalcMode::Manual) {
            self.remember_spill_areas()?;
        }
        let mut execute = || self.staged.execute(commands.clone());
        let (result, calculated) = if event_targets.is_some()
            && (self.application_events || self.workbook_calculate || !self.calculate_routes.is_empty())
        {
            ibis_doc_model::sheet_command::observe_sheet_calculations(execute)
        } else {
            (execute(), Vec::new())
        };
        result.map_err(|error| HostError::new(1004, error.to_string()))?;
        if !self.iteration_seeds.is_empty() {
            for command in &commands {
                if let Command::Sheet(SheetCommand::SetCells { sheet, edits }) = command {
                    for edit in edits {
                        self.iteration_seeds.remove(&(*sheet, edit.row, edit.column));
                    }
                }
            }
        }
        if !self.staged.presentation().workbook.as_ref().is_some_and(|book| book.calc_mode == CalcMode::Manual)
        {
            self.refresh_added_links(None)?;
            match commands.first() {
                Some(Command::Sheet(SheetCommand::SetCells { edits, .. })) => {
                    self.project_edits.extend(edits.iter().map(|edit| (worksheet, edit.row, edit.column)));
                }
                Some(Command::Sheet(SheetCommand::SetLegacyArray { range, .. })) => {
                    self.project_edits.push((worksheet, range.first_row, range.first_column));
                }
                _ => {}
            }
        }
        self.commands.extend(commands);
        self.writes += count;
        self.text_bytes += text_bytes;
        let mut calculated = calculated.into_iter();
        if !changes_first {
            for sheet in calculated.by_ref() {
                self.queue_calculation(sheet)?;
            }
        }
        if let Some(targets) = event_targets {
            for areas in targets.events() {
                self.queue_sheet_event(
                    worksheet,
                    self.change_routes.get(&worksheet).copied(),
                    self.workbook_change,
                    ("Worksheet_Change", "Workbook_SheetChange"),
                    areas,
                )?;
            }
        }
        for sheet in calculated {
            self.queue_calculation(sheet)?;
        }
        Ok(())
    }

    fn set_number_format(&mut self, range: &RangeObject, format: String) -> Result<(), HostError> {
        let count: u64 = range.areas.iter().copied().map(range_count).sum();
        if count > (MAX_CELL_WRITES - self.writes) as u64 {
            return Err(HostError::new(28, "VBA cell write limit exceeded"));
        }
        let text_bytes = format.len().saturating_mul(count as usize);
        if text_bytes > MAX_CELL_TEXT_BYTES - self.text_bytes {
            return Err(HostError::new(14, "VBA cell text budget exceeded"));
        }
        let sheet = self.sheet(range.worksheet)?;
        for (row, column) in range_cells(&range.areas) {
            ensure_writable(sheet, row, column)?;
        }
        let command = Command::Sheet(SheetCommand::SetFormat {
            sheet: range.worksheet,
            ranges: range.areas.to_vec(),
            change: StyleChange::NumberFormat(format),
        });
        self.staged
            .execute(vec![command.clone()])
            .map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.push(command);
        self.writes += count as usize;
        self.text_bytes += text_bytes;
        Ok(())
    }
}

fn visible_intervals(first: u32, last: u32, hidden: impl Fn(u32) -> bool) -> Vec<(u32, u32)> {
    let mut intervals: Vec<(u32, u32)> = Vec::new();
    for index in (first..=last).filter(|&index| !hidden(index)) {
        match intervals.last_mut() {
            Some((_, end)) if end.checked_add(1) == Some(index) => *end = index,
            _ => intervals.push((index, index)),
        }
    }
    intervals
}

fn range_cells(areas: &[CellRange]) -> impl Iterator<Item = (u32, u32)> {
    areas.iter().flat_map(|area| {
        (area.first_row..=area.last_row).flat_map(move |row| {
            (area.first_column..=area.last_column).map(move |column| (row, column))
        })
    })
}

fn merged_cell_state(sheet: &ibis_doc_model::Sheet, areas: &[CellRange]) -> Result<Value, HostError> {
    if areas.len().saturating_mul(sheet.merges.len()) > MAX_RANGE_COMBINATION_CHECKS {
        return Err(HostError::new(28, "VBA merge inspection limit exceeded"));
    }
    let merged: u64 = areas
        .iter()
        .flat_map(|area| {
            sheet
                .merges
                .iter()
                .filter_map(|merged| area.intersection(*merged))
        })
        .map(range_count)
        .sum();
    Ok(if merged == 0 {
        Value::Boolean(false)
    } else if merged == areas.iter().copied().map(range_count).sum::<u64>() {
        Value::Boolean(true)
    } else {
        Value::Null
    })
}

fn range_protection_flag(
    sheet: &ibis_doc_model::Sheet,
    areas: &[CellRange],
    default_style: &ibis_doc_model::CellStyle,
    name: &str,
) -> Value {
    let flag_at = |(row, column)| {
        let style = sheet
            .cell(row, column)
            .and_then(|cell| sheet.styles.get(cell.style as usize))
            .unwrap_or(default_style);
        if name == "locked" {
            !style.unlocked
        } else {
            style.formula_hidden
        }
    };
    let mut flags = range_cells(areas).map(flag_at);
    match flags.next() {
        Some(first) if flags.all(|flag| flag == first) => Value::Boolean(first),
        _ => Value::Null,
    }
}

fn formula_state(sheet: &ibis_doc_model::Sheet, areas: &[CellRange]) -> Result<Value, HostError> {
    let (row, column) = (areas[0].first_row, areas[0].first_column);
    legacy_arrays::check_array_inspection_budget(sheet, areas.len())?;
    let first_array = legacy_arrays::legacy_group_at(sheet, row, column);
    let mut remaining = MAX_SPARSE_RANGE_INSPECT_CELLS;
    let mut has_formula = false;
    let mut has_non_formula = false;
    for area in areas.iter().copied() {
        let cells = sheet.cells_in_rows(area.first_row, area.last_row);
        remaining = remaining.checked_sub(cells.len()).ok_or_else(|| {
            HostError::new(28, "VBA formula inspection limit exceeded")
        })?;
        let formulas = cells
            .iter()
            .filter(|cell| {
                area.contains_cell(cell.row, cell.column)
                    && cell.formula.is_some()
                    && !sheet.legacy_array_regions.contains_key(&(cell.row, cell.column))
            })
            .count() as u64;
        let legacy_cells: u64 = sheet
            .legacy_array_regions
            .values()
            .filter_map(|&region| region.intersection(area))
            .map(range_count)
            .sum();
        has_formula |= formulas + legacy_cells != 0;
        // Excel does not count the empty trailing cells of a range whose first cell
        // is a member of the CSE group as literals in HasFormula.
        has_non_formula |= if let Some((_, array)) = first_array {
            cells.iter().any(|cell| {
                area.contains_cell(cell.row, cell.column)
                    && !array.contains_cell(cell.row, cell.column)
                    && cell.formula.is_none()
                    && !cell.value.is_empty()
            })
        } else {
            formulas + legacy_cells < range_count(area)
        };
        if has_formula && has_non_formula {
            return Ok(Value::Null);
        }
    }
    Ok(Value::Boolean(has_formula))
}

fn entire_axes(areas: &[CellRange], rows: bool) -> Vec<CellRange> {
    areas
        .iter()
        .map(|area| {
            if rows {
                corners(area.first_row, 0, area.last_row, MAX_COLUMN)
            } else {
                corners(0, area.first_column, MAX_ROW, area.last_column)
            }
        })
        .collect()
}

fn r1c1_formula_property(property: &str) -> bool {
    matches!(property, "formular1c1" | "formula2r1c1")
}

fn read_range_values(
    sheet: &Sheet,
    workbook: Option<&ibis_doc_model::Workbook>,
    first_area: CellRange,
    name: &str,
    separators: Option<formula_local::Separators>,
) -> Result<Option<Value>, HostError> {
    let count = range_count(first_area);
    let (row, column) = (first_area.first_row, first_area.first_column);
    if !matches!(name, "value" | "value2") {
        legacy_arrays::check_array_inspection_budget(sheet, count as usize)?;
    }
    if count == 1 {
        return read_cell_value(sheet, workbook, row, column, name, separators).map(Some);
    }
    if count > MAX_RANGE_INSPECT_CELLS {
        return Err(HostError::new(28, "VBA range inspection limit exceeded"));
    }
    let mut values = Vec::with_capacity(count as usize);
    let mut text_bytes = 0usize;
    for (row, column) in range_cells(&[first_area]) {
        let value = read_cell_value(sheet, workbook, row, column, name, separators)?;
        if let Value::Text(text) = &value {
            text_bytes = text_bytes.saturating_add(text.len());
            if text_bytes > MAX_CELL_TEXT_BYTES {
                return Err(HostError::new(14, "VBA cell text budget exceeded"));
            }
        }
        values.push(value);
    }
    let rows = (first_area.last_row - first_area.first_row + 1) as i32;
    let columns = (first_area.last_column - first_area.first_column + 1) as i32;
    let array = VbaArray::matrix(rows, columns, values).expect("values fill the first area");
    Ok(Some(Value::Array(Box::new(array))))
}

fn read_cell_value(
    sheet: &Sheet,
    workbook: Option<&ibis_doc_model::Workbook>,
    row: u32,
    column: u32,
    property: &str,
    separators: Option<formula_local::Separators>,
) -> Result<Value, HostError> {
    let cell = sheet.cell(row, column);
    let r1c1 = r1c1_formula_property(property);
    if r1c1 || matches!(property, "formula" | "formula2") {
        let formula = legacy_arrays::legacy_formula_at(sheet, row, column).or_else(|| {
            cell.and_then(|cell| cell.formula.as_deref())
                .map(|formula| (formula, (row, column)))
        });
        if let Some((formula, origin)) = formula {
            let formula = if r1c1 {
                ibis_calc::formula::formula_to_r1c1(formula, Some(origin))
                    .ok_or_else(|| HostError::new(1004, "Could not convert the formula to R1C1"))?
            } else {
                formula.to_owned()
            };
            let formula = format!("={formula}");
            let formula = match separators {
                Some(separators) => separators.localize_references(formula, r1c1),
                None => formula,
            };
            return Ok(Value::Text(formula));
        }
        if cell.is_none_or(|cell| cell.value == CellValue::Empty) {
            return Ok(Value::Text(String::new()));
        }
    }
    Ok(match cell.map(|cell| &cell.value) {
        None | Some(CellValue::Empty) => Value::Empty,
        Some(CellValue::Bool(value)) => Value::Boolean(*value),
        Some(CellValue::Number(value)) if property == "value" => {
            let style = cell
                .and_then(|cell| sheet.styles.get(cell.style as usize))
                .or_else(|| workbook.and_then(|book| book.default_style.as_ref()));
            style.map_or(Value::Double(*value), |style| {
                formatted_cell_number(
                    *value,
                    &style.number_format,
                    workbook.is_some_and(|book| book.date1904),
                )
            })
        }
        Some(CellValue::Number(value)) => Value::Double(*value),
        Some(CellValue::Text(value)) => Value::Text(value.clone()),
        Some(CellValue::Error(error)) => CELL_ERRORS
            .iter()
            .find(|(_, _, cell_error)| cell_error == error)
            .map(|(_, number, _)| Value::Error(*number))
            .ok_or_else(|| HostError::new(13, format!("Unsupported worksheet error {error}")))?,
    })
}

fn numeric_control_number(value: Value) -> Result<i32, HostError> {
    let number = value
        .worksheet_number()
        .or_else(|| match value {
            Value::Empty => Some(0.),
            Value::Boolean(value) => Some(if value { -1. } else { 0. }),
            Value::Text(text) => text.trim().parse().ok(),
            _ => None,
        })
        .ok_or_else(|| HostError::new(13, "Numeric control property requires a number"))?
        .round_ties_even();
    if !(f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&number) {
        return Err(HostError::new(6, "Numeric control property exceeds a Long"));
    }
    Ok(number as i32)
}

fn set_numeric_control(
    control: &mut RuntimeControl,
    mut settings: NumericControl,
    property: &str,
    value: Value,
) -> Result<bool, HostError> {
    let bounds = settings.bounds();
    let slot = match property {
        "value" => None,
        "min" => Some(&mut settings.min),
        "max" => Some(&mut settings.max),
        "smallchange" => Some(&mut settings.small_change),
        "largechange" if settings.large_change.is_some() => settings.large_change.as_mut(),
        "orientation" => Some(&mut settings.orientation),
        "delay" => Some(&mut settings.delay),
        _ => return Err(HostError::new(438, "Unsupported numeric control property")),
    };
    let number = numeric_control_number(value)?;
    if property == "orientation" && !(-1..=1).contains(&number)
        || matches!(property, "delay" | "smallchange" | "largechange") && number < 0
        || property == "value" && !bounds.contains(&number)
    {
        return Err(HostError::new(
            380,
            "Invalid numeric control property value",
        ));
    }
    let before = control.numeric_value();
    let after = if let Some(slot) = slot {
        *slot = number;
        let bounds = settings.bounds();
        before.clamp(*bounds.start(), *bounds.end())
    } else {
        number
    };
    control.kind = ControlKind::Numeric(settings);
    if after != before {
        control.value = after.to_string();
    }
    Ok(after != before)
}

fn formatted_cell_number(number: f64, code: &str, date1904: bool) -> Value {
    use ibis_calc::numfmt::{DatePart, Token, numeric_section, parsed};

    let sections = parsed(code);
    let Some(section) = numeric_section(&sections, number) else {
        return Value::Double(number);
    };
    if section.is_date() {
        let has_calendar_date = section.tokens.iter().any(|token| {
            matches!(
                token,
                Token::Date(
                    DatePart::Year(_)
                        | DatePart::Month(_)
                        | DatePart::Day(_)
                        | DatePart::JaDay(_)
                        | DatePart::EraYear(_)
                        | DatePart::Era(_)
                        | DatePart::Buddhist(_)
                )
            )
        });
        if !has_calendar_date {
            return Value::Double(number);
        }
        // Bare fractional serials describe time of day and have no epoch to shift.
        let serial = if date1904 && number.abs() >= 1. {
            number + 1462.
        } else {
            number
        };
        return Value::from_date_serial(serial).unwrap_or(Value::Double(number));
    }
    let is_currency = section.explicit_currency || section.tokens.iter().any(|token| {
        matches!(token, Token::Literal(text) if text.contains(['$', '€', '£', '¥', '￥', '₩', '₹']))
    });
    if is_currency {
        return Value::from_currency_number(number).unwrap_or(Value::Double(number));
    }
    Value::Double(number)
}

fn formatted_range_text(
    sheet: &Sheet,
    cell: Option<&SheetCell>,
    style: &CellStyle,
    default_style: &CellStyle,
    date1904: bool,
    separators: Option<ibis_calc::numfmt::NumberSeparators>,
) -> String {
    let Some(cell) = cell else {
        return String::new();
    };
    let numeric = matches!(cell.value, CellValue::Number(_));
    if !numeric && !matches!(cell.value, CellValue::Bool(_) | CellValue::Error(_)) {
        return cell.text.clone();
    }
    let unshowable = numeric && !cell.text.is_empty() && cell.text.chars().all(|c| c == '#');
    let rendered = if let Some(separators) = separators && numeric && !unshowable {
        let formatted = ibis_calc::numfmt::format_with_separators(
            &cell.value, &style.number_format, date1904, separators,
        );
        (!formatted.overflow).then_some(formatted)
    } else {
        None
    };
    let initial_text = rendered.as_ref().map_or(cell.text.as_str(), |value| value.text.as_str());
    if (style.shrink && !unshowable)
        || style.align == CellAlign::Justify
        || (!numeric && style.align == CellAlign::Distributed)
        || matches!(
            style.vertical,
            ibis_doc_model::CellVerticalAlign::Justify
                | ibis_doc_model::CellVerticalAlign::Distributed
        )
    {
        return initial_text.to_owned();
    }
    let mut columns = cell.column..=cell.column;
    if let Some(merged) = sheet.merge_at(cell.row, cell.column) {
        columns = merged.first_column..=merged.last_column;
    }
    if columns.clone().all(|column| sheet.is_col_hidden(column)) {
        if let CellValue::Number(number) = cell.value
            && style.number_format.eq_ignore_ascii_case("General")
        {
            let digit = number.round();
            return if number >= 0.0 && digit < 10.0 {
                (digit as u8).to_string()
            } else {
                "#".into()
            };
        }
        return String::new();
    }
    if matches!(cell.value, CellValue::Error(_)) {
        return cell.text.clone();
    }
    let column_width = columns
        .map(|column| {
            sheet
                .columns
                .get(column as usize)
                .copied()
                .unwrap_or(sheet.default_column)
        })
        .sum::<i64>() as f32
        / EMU_PER_POINT as f32;
    #[cfg(target_os = "macos")]
    let font = range_autofit::screen_font(style, default_style);
    #[cfg(windows)]
    let dpi = f64::from(picture_screen_dpi().0);
    let glyph_width = |text: &str| {
        #[cfg(target_os = "macos")]
        if let Some(width) = font.as_ref().and_then(|font| range_autofit::numeric_screen_width(font, text)) {
            return width;
        }
        #[cfg(windows)]
        if dpi > 0.0 && let Some(width) = ibis_formats::font_digit::text_width_at(
            style.font.as_deref().or(default_style.font.as_deref()).unwrap_or("Calibri"),
            f64::from(style.font_size.max(100)) / 100., style.bold, text, dpi,
        ) {
            // GDI reports device pixels. Range widths are in points.
            return (f64::from(width) * 72.0 / dpi) as f32;
        }
        range_autofit::measure_text_pt(text, style, default_style)
    };
    let digit = glyph_width("0");
    let mut room = column_width;
    #[cfg(target_os = "macos")]
    {
        // The workbook model stores Windows layout points. Express that column
        // in Normal-font characters before fitting against Mac screen advances.
        let family = default_style.font.as_deref();
        let pt = f64::from(default_style.font_size) / 100.;
        let model_digit = ibis_formats::EXCEL_METRICS.digit_pt(family, pt) as f32;
        let mac_digit = ibis_formats::ExcelMetrics::Mac.digit_pt(family, pt) as f32;
        room = ((room - 3.75) / model_digit * mac_digit + 5.).round();
    }
    let grid = if cfg!(target_os = "macos") { 1. } else { 0.75 };
    let padding = if numeric { digit / 2. + grid } else { 5. * grid };
    room = (room - padding - style.indent as f32 * 9.).clamp(0., 32_767.);
    // On the Mac an exact boundary leaves the last screen pixel for the grid.
    if cfg!(target_os = "macos") && numeric { room = (room.ceil() - 1.).max(0.); }
    let general = match cell.value {
        CellValue::Number(n) if style.number_format.eq_ignore_ascii_case("General") => {
            Some((n, separators.unwrap_or(ibis_calc::numfmt::NumberSeparators::INVARIANT)))
        }
        _ => None,
    };
    let measure = |text: &str| {
        if general.is_some() && text.bytes().all(|ch| ch.is_ascii_digit() || ch == b'.') {
            return digit * text.len() as f32;
        }
        glyph_width(text)
    };
    let mut text = initial_text.to_owned();
    let mut width = measure(&text);
    if let Some((offset, character)) = rendered.and_then(|value| value.fill)
        && text.is_char_boundary(offset) && width < room
    {
        let fill_width = glyph_width(character.encode_utf8(&mut [0; 4]));
        if fill_width > 0.0 {
            let count = ((room - width) / fill_width).floor().min(32767.) as usize;
            text.insert_str(offset, &character.to_string().repeat(count));
            width = measure(&text);
        }
    }
    ibis_calc::numfmt::fit_display_number_local(&mut text, &mut width, room, numeric, general, measure);
    if text.is_empty() && general.is_some() { text.push('#'); }
    text
}

fn range_display_text(
    sheet: &Sheet,
    areas: &[CellRange],
    default_style: &CellStyle,
    date1904: bool,
    separators: Option<ibis_calc::numfmt::NumberSeparators>,
) -> Result<Value, HostError> {
    if areas.iter().copied().map(range_count).sum::<u64>() > MAX_RANGE_INSPECT_CELLS {
        return Err(HostError::new(28, "VBA range inspection limit exceeded"));
    }
    let cell_style = |row, column| {
        sheet.cell(row, column)
            .and_then(|cell| sheet.styles.get(cell.style as usize))
            .unwrap_or(default_style)
    };
    let content = |row, column| {
        sheet.cell(row, column).map_or((&CellValue::Empty, None, ""), |cell| {
            (&cell.value, cell.formula.as_deref(), cell.text.as_str())
        })
    };
    let row = areas[0].first_row;
    let column = areas[0].first_column;
    let first_content = content(row, column);
    let first_style = cell_style(row, column);
    let first_text = formatted_range_text(sheet, sheet.cell(row, column), first_style, default_style, date1904, separators);
    let same = range_cells(areas).all(|(r, c)| {
        (r, c) == (row, column)
            || (content(r, c) == first_content && cell_style(r, c) == first_style
                && formatted_range_text(sheet, sheet.cell(r, c), first_style, default_style, date1904, separators) == first_text)
    });
    Ok(if same { Value::Text(first_text) } else { Value::Null })
}

fn cell_input(
    value: Value,
    property: &str,
    date1904: bool,
    point: (u32, u32),
) -> Result<CellInput, HostError> {
    Ok(match value {
        Value::Empty => CellInput::Clear,
        Value::Currency(units) if property == "value" => {
            let cents = units / 100
                + if (units % 100).abs() >= 50 {
                    units.signum()
                } else {
                    0
                };
            CellInput::Value(CellValue::Number(cents as f64 / 100.))
        }
        Value::Date(serial) if property == "value" && serial <= -1. => {
            return Err(HostError::new(
                1004,
                "The date precedes the worksheet calendar",
            ));
        }
        Value::Date(serial)
            if property == "value" && date1904 && serial.is_finite() && serial >= 1. =>
        {
            CellInput::Value(CellValue::Number(serial - 1462.))
        }
        value if let Some(number) = value.worksheet_number() => {
            CellInput::Value(CellValue::Number(number))
        }
        Value::Boolean(value) => CellInput::Value(CellValue::Bool(value)),
        Value::Error(number) => CELL_ERRORS
            .iter()
            .find(|(_, code, _)| *code == number)
            .map(|(_, _, error)| CellInput::Value(CellValue::Error(*error)))
            .ok_or_else(|| HostError::new(13, format!("Unsupported worksheet error {number}")))?,
        Value::Text(text)
            if matches!(property, "formula" | "formula2") || r1c1_formula_property(property) =>
        {
            if text.is_empty() {
                CellInput::Clear
            } else {
                match ibis_calc::input::parse_input(&text, date1904) {
                    ibis_calc::input::Typed::Formula(formula)
                        if r1c1_formula_property(property) =>
                    {
                        let formula = ibis_calc::formula::formula_from_r1c1(&formula, point)
                            .filter(|formula| ibis_calc::formula::parse(formula).is_ok())
                            .ok_or_else(|| {
                                HostError::new(1004, "Invalid R1C1 worksheet formula")
                            })?;
                        CellInput::Formula(formula)
                    }
                    ibis_calc::input::Typed::Formula(formula) if property == "formula2" => {
                        ibis_calc::formula::parse(&formula)
                            .map_err(|_| HostError::new(1004, "Invalid worksheet formula"))?;
                        CellInput::Formula(formula)
                    }
                    ibis_calc::input::Typed::Formula(formula) => CellInput::Formula(formula),
                    ibis_calc::input::Typed::Value(value, _) => CellInput::Value(value),
                }
            }
        }
        Value::Text(text) => CellInput::Value(CellValue::Text(text)),
        _ => return Err(HostError::new(13, "Unsupported worksheet value")),
    })
}

fn parse_range_value_text(
    text: &str,
    date1904: bool,
    formula_error: u16,
    numbers: Option<ibis_calc::input::ImportNumberOptions>,
) -> Result<(CellInput, Option<&'static str>), HostError> {
    use ibis_calc::input::{Typed, parse_imported, parse_imported_with_numbers};

    if text.is_empty() {
        return Ok((CellInput::Clear, None));
    }
    let parsed = match numbers {
        Some(numbers) => parse_imported_with_numbers(text, date1904, numbers),
        None => parse_imported(text, date1904),
    };
    Ok(match parsed {
        Typed::Formula(formula) => {
            ibis_calc::formula::parse(&formula)
                .map_err(|_| HostError::new(formula_error, "Invalid worksheet formula"))?;
            (CellInput::Formula(formula), None)
        }
        Typed::Value(value, hint) => {
            // The numeric input parser also recognizes ISO calendar dates.
            let iso_date = matches!(text.as_bytes(), [a, b, c, d, b'-', e, f, b'-', g, h]
                if [a, b, c, d, e, f, g, h].into_iter().all(u8::is_ascii_digit));
            let hint = if iso_date && matches!(value, CellValue::Number(_)) {
                Some("m/d/yy")
            } else {
                hint
            };
            (CellInput::Value(value), hint)
        }
    })
}

fn range_value_text_for_format(
    text: &str,
    format: &str,
    parsed: impl FnOnce() -> Result<(CellInput, Option<&'static str>), HostError>,
) -> Result<(CellInput, Option<&'static str>), HostError> {
    if format == "@" {
        let literal = text.strip_prefix('\'').unwrap_or(text);
        return Ok((CellInput::Value(CellValue::Text(literal.into())), None));
    }
    let (input, auto_format) = parsed()?;
    Ok((
        input,
        auto_format.filter(|_| format.eq_ignore_ascii_case("General")),
    ))
}

fn range_value_arguments(arguments: &[Value]) -> Result<(), HostError> {
    match arguments {
        [] | [Value::Missing] => Ok(()),
        [value] if value.worksheet_number() == Some(10.) => Ok(()),
        [_] => Err(HostError::new(1004, "Unsupported Range.Value data type")),
        _ => Err(HostError::new(
            450,
            "Range.Value takes one optional argument",
        )),
    }
}

fn adjusted_range(areas: &[CellRange], resize: bool, arguments: &[Value]) -> Result<Vec<CellRange>, HostError> {
    if arguments.len() > 2 {
        return Err(HostError::new(450, "Range.Offset and Resize take at most two arguments"));
    }
    let rows = range_geometry_argument(arguments.first())?;
    let columns = range_geometry_argument(arguments.get(1))?;
    let adjusted = if !resize {
        let rows = rows.unwrap_or(0);
        let columns = columns.unwrap_or(0);
        areas
            .iter()
            .map(|&area| shift_range(area, rows, columns))
            .collect::<Result<Vec<_>, HostError>>()?
    } else {
        let [area] = areas else {
            return Err(HostError::new(1004, "Resize requires a contiguous Range"));
        };
        if rows.is_some_and(|rows| rows <= 0)
            || columns.is_some_and(|columns| columns <= 0)
        {
            return Err(HostError::new(1004, "Resize requires positive dimensions"));
        }
        let last_row = rows.map_or(i64::from(area.last_row), |rows| {
            i64::from(area.first_row) + rows - 1
        });
        let last_column = columns.map_or(i64::from(area.last_column), |columns| {
            i64::from(area.first_column) + columns - 1
        });
        vec![CellRange {
            last_row: bounded_coordinate(last_row, MAX_ROW)?,
            last_column: bounded_coordinate(last_column, MAX_COLUMN)?,
            ..*area
        }]
    };
    Ok(adjusted)
}

fn worksheet_used_range(sheet: &Sheet) -> CellRange {
    sheet.cells.iter()
        .map(|cell| corners(cell.row, cell.column, cell.row, cell.column))
        .reduce(|bounds, cell| CellRange {
            first_row: bounds.first_row.min(cell.first_row),
            first_column: bounds.first_column.min(cell.first_column),
            last_row: bounds.last_row.max(cell.last_row),
            last_column: bounds.last_column.max(cell.last_column),
        })
        .unwrap_or_else(|| corners(0, 0, 0, 0))
}

fn corners(row: u32, column: u32, end_row: u32, end_column: u32) -> CellRange {
    CellRange {
        first_row: row.min(end_row),
        first_column: column.min(end_column),
        last_row: row.max(end_row),
        last_column: column.max(end_column),
    }
}

fn range_end_cell(sheet: &Sheet, area: CellRange, arguments: &[Value]) -> Result<CellRange, HostError> {
    let direction = match arguments {
        [] | [Value::Missing] => return Err(HostError::new(449, "Range.End requires Direction")),
        [direction] => range_geometry_argument(Some(direction))?,
        _ => return Err(HostError::new(450, "Range.End takes one argument")),
    };
    let (vertical, forward) = match direction {
        Some(XL_UP) => (true, false),
        Some(XL_DOWN) => (true, true),
        Some(XL_TO_LEFT) => (false, false),
        Some(XL_TO_RIGHT) => (false, true),
        _ => return Err(HostError::new(1004, "Invalid Range.End direction")),
    };
    let (row, column) = range_end(sheet, area.first_row, area.first_column, vertical, forward);
    Ok(corners(row, column, row, column))
}

fn range_end(sheet: &Sheet, row: u32, column: u32, vertical: bool, forward: bool) -> (u32, u32) {
    let (start, maximum) = if vertical {
        (row, MAX_ROW)
    } else {
        (column, MAX_COLUMN)
    };
    let coordinates = |index| {
        if vertical {
            (index, column)
        } else {
            (row, index)
        }
    };
    let visible = |index| {
        if vertical {
            !sheet.is_row_hidden(index)
        } else {
            !sheet.is_col_hidden(index)
        }
    };
    let occupied = |cell: &SheetCell| !cell.value.is_empty() || cell.formula.is_some();
    let filled = |index| {
        let (row, column) = coordinates(index);
        sheet.cell(row, column).is_some_and(occupied)
    };
    let following = |index: u32| {
        if forward {
            (index + 1..=maximum).find(|&index| visible(index))
        } else {
            (0..index).rev().find(|&index| visible(index))
        }
    };
    let Some(first) = following(start) else {
        return (row, column);
    };
    if filled(start) && filled(first) {
        let mut last = first;
        while let Some(next) = following(last).filter(|&next| filled(next)) {
            last = next;
        }
        return coordinates(last);
    }

    // Find the next occupied cell through the sparse row index, even if the gap spans the grid.
    let cells = if !vertical {
        sheet.cells_in_rows(row, row)
    } else if forward {
        sheet.cells_in_rows(first, maximum)
    } else {
        sheet.cells_in_rows(0, first)
    };
    let candidate = |cell: &SheetCell| {
        let index = if vertical { cell.row } else { cell.column };
        let after_start = if forward {
            index >= first
        } else {
            index <= first
        };
        (after_start
            && coordinates(index) == (cell.row, cell.column)
            && occupied(cell)
            && visible(index))
        .then_some(index)
    };
    let target = if forward {
        cells
            .iter()
            .find_map(candidate)
            .or_else(|| (first..=maximum).rev().find(|&index| visible(index)))
    } else {
        cells
            .iter()
            .rev()
            .find_map(candidate)
            .or_else(|| (0..=first).find(|&index| visible(index)))
    };
    coordinates(target.unwrap_or(first))
}

// Excel resolves # on the source sheet before applying Range.Range's offset.
fn spill_address(
    sheet: &Sheet,
    address: &str,
    origin: Option<CellRange>,
) -> Result<CellRange, HostError> {
    let endpoint = |text: &str| {
        let text = text.trim();
        let cell = parse_cell(text.strip_suffix('#').unwrap_or(text))
            .ok_or_else(|| HostError::new(1004, "Invalid spill endpoint"))?;
        let key = (cell.row, cell.column);
        if text.ends_with('#') {
            sheet.spills.get(&key).copied()
                .filter(|&area| active_spill(sheet, key, area))
                .ok_or_else(|| HostError::new(1004, "The formula cell has no active spill"))
        } else {
            Ok(corners(cell.row, cell.column, cell.row, cell.column))
        }
    };
    let area = if let Some((left, right)) = address.split_once(':') {
        let a = endpoint(left)?;
        let b = endpoint(right)?;
        corners(
            a.first_row.min(b.first_row),
            a.first_column.min(b.first_column),
            a.last_row.max(b.last_row),
            a.last_column.max(b.last_column),
        )
    } else {
        endpoint(address)?
    };
    match origin {
        Some(base) => shift_range(area, i64::from(base.first_row), i64::from(base.first_column)),
        None => Ok(area),
    }
}

fn parse_range_at(address: &str, origin: Option<CellRange>) -> Result<CellRange, HostError> {
    let area = match parse_rectangle(address) {
        Ok(area) => area,
        Err(error) => {
            let mut terms = address.split_ascii_whitespace();
            let first = terms.next().ok_or(error)?;
            terms.try_fold(parse_rectangle(first)?, |area, term| {
                area.intersection(parse_rectangle(term)?)
                    .ok_or_else(|| HostError::new(1004, "The range intersection is empty"))
            })?
        }
    };
    match origin {
        Some(base) => shift_range(area, i64::from(base.first_row), i64::from(base.first_column)),
        None => Ok(area),
    }
}

fn parse_rectangle(address: &str) -> Result<CellRange, HostError> {
    let address = address.trim();
    let (first, last) = address.split_once(':').unwrap_or((address, address));
    if let (Some(first), Some(last)) = (parse_cell(first), parse_cell(last)) {
        return Ok(corners(first.row, first.column, last.row, last.column));
    }
    let column = |endpoint: &str| {
        let endpoint = endpoint.trim();
        let letters = endpoint.strip_prefix('$').unwrap_or(endpoint);
        (1..=3)
            .contains(&letters.len())
            .then_some(letters)
            .and_then(column_index)
    };
    let row = |endpoint: &str| {
        let endpoint = endpoint.trim();
        let digits = endpoint.strip_prefix('$').unwrap_or(endpoint);
        if !digits.bytes().all(|byte| byte.is_ascii_digit()) {
            return None;
        }
        digits
            .parse::<u32>()
            .ok()
            .filter(|row| (1..=MAX_ROW + 1).contains(row))
            .map(|row| row - 1)
    };
    if address.contains(':') {
        if let (Some(first), Some(last)) = (column(first), column(last)) {
            return Ok(corners(0, first, MAX_ROW, last));
        }
        if let (Some(first), Some(last)) = (row(first), row(last)) {
            return Ok(corners(first, 0, last, MAX_COLUMN));
        }
    }
    Err(HostError::new(
        1004,
        "Expected an A1 cell or rectangular address",
    ))
}

pub(crate) fn cut_move_target(source: CellRange, row: u32, column: u32) -> Result<CellRange, HostError> {
    Ok(corners(
        row,
        column,
        bounded_coordinate(
            i64::from(row) + i64::from(source.last_row) - i64::from(source.first_row),
            MAX_ROW,
        )?,
        bounded_coordinate(
            i64::from(column) + i64::from(source.last_column) - i64::from(source.first_column),
            MAX_COLUMN,
        )?,
    ))
}

pub(crate) fn validate_cut_move(
    sheet: &Sheet,
    source: CellRange,
    to: CellRange,
    budget: usize,
) -> Result<usize, HostError> {
    let overlap = source.intersection(to).map_or(0, range_count);
    let writes = 2 * range_count(source) - overlap;
    if writes > budget as u64 {
        return Err(HostError::new(28, "VBA cell write limit exceeded"));
    }
    if sheet.merges.iter().any(|&merged| {
        let in_source = merged.intersection(source);
        let in_target = merged.intersection(to);
        in_source.is_some() && in_source != Some(merged)
            || in_source.is_none() && in_target.is_some() && merged != to
    }) {
        return Err(HostError::new(
            1004,
            "Cannot cut or overwrite part of a merged range",
        ));
    }
    if sheet.spills.values().any(|&spill| {
        spill.intersection(to).is_some() && spill.intersection(source) != Some(spill)
    }) {
        return Err(HostError::new(
            1004,
            "Cannot overwrite an existing spilled array",
        ));
    }
    let affected = |range: CellRange| {
        range.intersection(source).is_some() || range.intersection(to).is_some()
    };
    if sheet.pivots.iter().any(|pivot| {
        affected(pivot.location)
            || crate::pivot_protect::page_block(pivot).is_some_and(affected)
    }) {
        return Err(HostError::new(1004, "Range.Cut would change a PivotTable"));
    }
    for (row, column) in range_cells(&[source, to]) {
        ensure_writable(sheet, row, column)?;
    }
    Ok(writes as usize)
}

fn range_count(range: CellRange) -> u64 {
    u64::from(range.last_row - range.first_row + 1)
        * u64::from(range.last_column - range.first_column + 1)
}

fn format_range_address<'a>(
    areas: &[CellRange],
    arguments: &[Value],
    separators: Option<formula_local::Separators>,
    workbook_sheet: impl FnOnce() -> Result<(&'a str, &'a str), HostError>,
    relative_to: impl FnOnce(ObjectHandle) -> Result<CellRange, HostError>,
) -> Result<String, HostError> {
    if arguments.len() > 5 {
        return Err(HostError::new(450, "Range.Address takes at most five arguments"));
    }
    let row_absolute = address_flag(arguments.first(), true)?;
    let column_absolute = address_flag(arguments.get(1), true)?;
    let r1c1 = match range_geometry_argument(arguments.get(2))? {
        None | Some(1) => false,
        Some(-4150) => true,
        _ => return Err(HostError::new(1004, "Invalid reference style")),
    };
    let mut result = if address_flag(arguments.get(3), false)? {
        let (book, sheet) = workbook_sheet()?;
        ibis_calc::formula::sheet_prefix(&ibis_calc::formula::SheetRef {
            first: sheet.into(),
            last: None,
            book: Some(book.into()),
            path: None,
        })
    } else {
        String::new()
    };
    let origin = if r1c1 && (!row_absolute || !column_absolute) {
        match arguments.get(4) {
            None | Some(Value::Missing) => (0, 0),
            Some(Value::Object(handle)) => {
                let area = relative_to(*handle)?;
                (area.first_row, area.first_column)
            }
            _ => return Err(HostError::new(13, "RelativeTo requires a Range")),
        }
    } else {
        (0, 0)
    };
    let axis_letters = separators.map_or(['R', 'C'], formula_local::Separators::axis_letters);
    let address = RangeAddress { row_absolute, column_absolute, r1c1, origin, axis_letters };
    for (index, area) in areas.iter().enumerate() {
        if index > 0 {
            result.push(',');
        }
        result.push_str(&address.format(*area));
    }
    Ok(result)
}

struct RangeAddress {
    row_absolute: bool,
    column_absolute: bool,
    r1c1: bool,
    origin: (u32, u32),
    axis_letters: [char; 2],
}

impl RangeAddress {
    fn axis(&self, coordinate: u32, row: bool) -> String {
        let absolute = if row {
            self.row_absolute
        } else {
            self.column_absolute
        };
        if self.r1c1 {
            let axis = self.axis_letters[usize::from(!row)];
            if absolute {
                return format!("{axis}{}", coordinate + 1);
            }
            let origin = if row { self.origin.0 } else { self.origin.1 };
            let offset = i64::from(coordinate) - i64::from(origin);
            return if offset == 0 {
                axis.to_string()
            } else {
                format!("{axis}[{offset}]")
            };
        }
        let marker = if absolute { "$" } else { "" };
        if row {
            format!("{marker}{}", coordinate + 1)
        } else {
            let cell = ibis_doc_model::cell_name(coordinate, 0);
            let column = cell
                .strip_suffix('1')
                .expect("row zero is written as row 1");
            format!("{marker}{column}")
        }
    }

    fn cell(&self, row: u32, column: u32) -> String {
        let row = self.axis(row, true);
        let column = self.axis(column, false);
        if self.r1c1 {
            format!("{row}{column}")
        } else {
            format!("{column}{row}")
        }
    }

    fn format(&self, range: CellRange) -> String {
        let whole_rows = range.first_column == 0 && range.last_column == MAX_COLUMN;
        let whole_columns = range.first_row == 0 && range.last_row == MAX_ROW;
        if whole_rows && !whole_columns {
            return format!(
                "{}:{}",
                self.axis(range.first_row, true),
                self.axis(range.last_row, true)
            );
        }
        if whole_columns && !whole_rows {
            return format!(
                "{}:{}",
                self.axis(range.first_column, false),
                self.axis(range.last_column, false)
            );
        }
        let first = self.cell(range.first_row, range.first_column);
        if range_count(range) == 1 {
            first
        } else {
            format!("{first}:{}", self.cell(range.last_row, range.last_column))
        }
    }
}

fn address_flag(value: Option<&Value>, default: bool) -> Result<bool, HostError> {
    match value {
        None | Some(Value::Missing) => Ok(default),
        Some(Value::Empty) => Ok(false),
        Some(Value::Boolean(value)) => Ok(*value),
        Some(Value::Byte(value)) => Ok(*value != 0),
        Some(Value::Integer(value)) => Ok(*value != 0),
        Some(Value::Long(value)) => Ok(*value != 0),
        Some(Value::LongLong(value)) => Ok(*value != 0),
        Some(Value::Single(value)) => Ok(*value != 0.0),
        Some(Value::Double(value)) => Ok(*value != 0.0),
        Some(Value::Text(value)) if value.eq_ignore_ascii_case("true") => Ok(true),
        Some(Value::Text(value)) if value.eq_ignore_ascii_case("false") => Ok(false),
        Some(Value::Text(value)) => value
            .trim()
            .parse::<f64>()
            .map(|number| number != 0.0)
            .map_err(|_| HostError::new(13, "Expected a Boolean address argument")),
        Some(Value::Null) => Err(HostError::new(94, "Invalid use of Null")),
        _ => Err(HostError::new(13, "Expected a Boolean address argument")),
    }
}

#[cfg(windows)]
fn windows_environment(selector: &Value) -> Result<Value, HostError> {
    use std::os::windows::ffi::{OsStrExt, OsStringExt};

    match selector {
        Value::Long(index) => {
            let Some(index) = usize::try_from(*index).ok().and_then(|index| index.checked_sub(1)) else {
                return Ok(Value::Text(String::new()));
            };
            let Some((name, value)) = std::env::vars_os().nth(index) else {
                return Ok(Value::Text(String::new()));
            };
            Ok(Value::from_utf16(name.encode_wide().chain([u16::from(b'=')]).chain(value.encode_wide()).collect()))
        }
        Value::Text(_) | Value::Utf16(_) => {
            let units = match selector {
                Value::Text(text) => std::borrow::Cow::Owned(text.encode_utf16().collect::<Vec<_>>()),
                Value::Utf16(units) => std::borrow::Cow::Borrowed(units.as_slice()),
                _ => unreachable!(),
            };
            if units.is_empty() || units.iter().any(|&unit| unit == 0 || unit == u16::from(b'=')) {
                return Ok(Value::Text(String::new()));
            }
            Ok(std::env::var_os(std::ffi::OsString::from_wide(&units))
                .map_or_else(|| Value::Text(String::new()), |value| Value::from_utf16(value.encode_wide().collect())))
        }
        _ => Err(HostError::new(13, "Invalid environment argument")),
    }
}

fn ensure_unlocked(sheet: &Sheet, row: u32, column: u32) -> Result<(), HostError> {
    let style = sheet
        .cell(row, column)
        .and_then(|cell| sheet.styles.get(cell.style as usize));
    if sheet.protection.is_some() && style.is_none_or(|style| !style.unlocked) {
        return Err(HostError::new(1004, "The worksheet cell is locked"));
    }
    Ok(())
}

fn ensure_writable(sheet: &Sheet, row: u32, column: u32) -> Result<(), HostError> {
    if sheet.legacy_array_regions.values().any(|area| area.contains_cell(row, column)) {
        return Err(HostError::new(1004, "The write intersects a legacy array formula"));
    }
    ensure_writable_non_array(sheet, row, column)
}

fn ensure_writable_non_array(sheet: &Sheet, row: u32, column: u32) -> Result<(), HostError> {
    ensure_unlocked(sheet, row, column)?;
    if sheet
        .merge_at(row, column)
        .is_some_and(|merge| (row, column) != (merge.first_row, merge.first_column))
        || sheet.spills.iter().any(|(&anchor, &range)| {
            anchor != (row, column)
                && range.contains_cell(row, column)
                && active_spill(sheet, anchor, range)
        })
    {
        return Err(HostError::new(
            1004,
            "The write intersects merged or spilled cells",
        ));
    }
    Ok(())
}

fn spill_region(sheet: &Sheet, areas: &[CellRange], name: &str) -> Result<CellRange, HostError> {
    if areas.len() != 1 || range_count(areas[0]) != 1 {
        return Err(HostError::new(
            1004,
            "The spill property requires a single cell",
        ));
    }
    let (row, column) = (areas[0].first_row, areas[0].first_column);
    let (anchor, spill) = sheet
        .spills
        .iter()
        .find(|&(&anchor, &spill)| {
            (if name == "spillparent" {
                spill.contains_cell(row, column)
            } else {
                anchor == (row, column)
            }) && active_spill(sheet, anchor, spill)
        })
        .ok_or_else(|| HostError::new(1004, "The cell has no active spill"))?;
    let result = if name == "spillparent" {
        corners(anchor.0, anchor.1, anchor.0, anchor.1)
    } else {
        *spill
    };
    Ok(result)
}

fn spill_state(sheet: &Sheet, areas: &[CellRange]) -> Result<Value, HostError> {
    if areas.len().saturating_mul(sheet.spills.len()) > MAX_RANGE_COMBINATION_CHECKS {
        return Err(HostError::new(28, "VBA spill inspection limit exceeded"));
    }
    let covered: u64 = sheet
        .spills
        .iter()
        .filter(|&(&anchor, &spill)| active_spill(sheet, anchor, spill))
        .flat_map(|(_, &spill)| {
            areas
                .iter()
                .filter_map(move |area| area.intersection(spill))
        })
        .map(range_count)
        .sum();
    let total: u64 = areas.iter().copied().map(range_count).sum();
    Ok(if covered == 0 {
        Value::Boolean(false)
    } else if covered == total {
        Value::Boolean(true)
    } else {
        Value::Null
    })
}

fn active_spill(sheet: &Sheet, (row, column): (u32, u32), area: CellRange) -> bool {
    range_count(area) > 1
        && sheet.cell(row, column).is_some_and(|cell| {
            cell.formula.is_some() && cell.value != CellValue::Error(CellError::Spill)
        })
}

fn excel_index(value: &Value, maximum: u32) -> Result<u32, HostError> {
    let value = match *value {
        Value::Byte(value) => f64::from(value),
        Value::Integer(value) => f64::from(value),
        Value::Long(value) => f64::from(value),
        Value::LongLong(value) => value as f64,
        Value::Single(value) => f64::from(value),
        Value::Double(value) => value,
        _ => return Err(HostError::new(13, "Expected a worksheet index")),
    };
    let value = value.round_ties_even();
    if (1.0..=f64::from(maximum) + 1.0).contains(&value) {
        Ok((value - 1.0) as u32)
    } else {
        Err(HostError::new(1004, "Cell index is outside the worksheet"))
    }
}

fn range_axis_selection(
    area: CellRange,
    view: RangeView,
    arguments: &[Value],
) -> Result<(CellRange, RangeView), HostError> {
    let index = |value: &Value| {
        if view == RangeView::Columns {
            range_column_index(value)
        } else {
            range_geometry_argument(Some(value))?
                .ok_or_else(|| HostError::new(449, "An axis index is required"))
        }
    };
    let (first, last) = if let [Value::Text(interval)] = arguments
        && let Some((first, last)) = interval.split_once(':')
    {
        let endpoint = |value: &str| {
            let value = value.trim();
            index(&Value::Text(
                value.strip_prefix('$').unwrap_or(value).into(),
            ))
        };
        (endpoint(first)?, endpoint(last)?)
    } else {
        match arguments {
            [] => return Ok((area, view)),
            [value] => {
                let index = index(value)?;
                (index, index)
            }
            _ => return Err(HostError::new(450, "Expected one axis index")),
        }
    };
    let area = if view == RangeView::Rows {
        let start = bounded_coordinate(i64::from(area.first_row) + first - 1, MAX_ROW)?;
        let end = bounded_coordinate(i64::from(area.first_row) + last - 1, MAX_ROW)?;
        CellRange {
            first_row: start.min(end),
            last_row: start.max(end),
            ..area
        }
    } else {
        let start = bounded_coordinate(i64::from(area.first_column) + first - 1, MAX_COLUMN)?;
        let end = bounded_coordinate(i64::from(area.first_column) + last - 1, MAX_COLUMN)?;
        CellRange {
            first_column: start.min(end),
            last_column: start.max(end),
            ..area
        }
    };
    Ok((area, RangeView::Cells))
}

fn cell_range_item(area: CellRange, arguments: &[Value]) -> Result<CellRange, HostError> {
    let (row, column) = match arguments {
        [] | [Value::Missing] | [Value::Missing, _] => {
            return Err(HostError::new(449, "RowIndex is required"));
        }
        [index] | [index, Value::Missing] => {
            let index = range_geometry_argument(Some(index))?.unwrap_or(0) - 1;
            let width = i64::from(area.last_column - area.first_column + 1);
            (index.div_euclid(width), index.rem_euclid(width))
        }
        [row, column] => (
            range_geometry_argument(Some(row))?.unwrap_or(0) - 1,
            range_column_index(column)? - 1,
        ),
        _ => return Err(HostError::new(450, "Range.Item takes at most two arguments")),
    };
    let row = bounded_coordinate(i64::from(area.first_row) + row, MAX_ROW)?;
    let column = bounded_coordinate(i64::from(area.first_column) + column, MAX_COLUMN)?;
    Ok(corners(row, column, row, column))
}

fn range_column_index(value: &Value) -> Result<i64, HostError> {
    if let Value::Text(column) = value
        && !column.is_empty()
        && column.bytes().all(|byte| byte.is_ascii_alphabetic())
    {
        return parse_cell(&format!("{}1", column.to_ascii_uppercase()))
            .map(|cell| i64::from(cell.column) + 1)
            .ok_or_else(|| HostError::new(1004, "Invalid column index"));
    }
    range_geometry_argument(Some(value))?
        .ok_or_else(|| HostError::new(449, "A column index is required"))
}

fn range_geometry_argument(value: Option<&Value>) -> Result<Option<i64>, HostError> {
    let number = match value {
        None | Some(Value::Missing) => return Ok(None),
        Some(Value::Empty) => 0.,
        Some(Value::Boolean(value)) => {
            if *value {
                -1.
            } else {
                0.
            }
        }
        Some(Value::Byte(value)) => f64::from(*value),
        Some(Value::Integer(value)) => f64::from(*value),
        Some(Value::Long(value)) => f64::from(*value),
        Some(Value::LongLong(value)) => *value as f64,
        Some(Value::Single(value)) => f64::from(*value),
        Some(Value::Double(value)) => *value,
        Some(Value::Text(value)) => value
            .trim()
            .parse::<f64>()
            .map_err(|_| HostError::new(13, "Expected a numeric Range dimension"))?,
        Some(Value::Null) => return Err(HostError::new(94, "Invalid use of Null")),
        _ => return Err(HostError::new(13, "Expected a numeric Range dimension")),
    };
    let number = number.round_ties_even();
    if !(f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&number) {
        return Err(HostError::new(6, "Range dimension overflow"));
    }
    Ok(Some(number as i64))
}

fn bounded_coordinate(value: i64, maximum: u32) -> Result<u32, HostError> {
    if (0..=i64::from(maximum)).contains(&value) {
        Ok(value as u32)
    } else {
        Err(HostError::new(
            1004,
            "The resulting Range is outside the worksheet",
        ))
    }
}

fn shift_range(area: CellRange, rows: i64, columns: i64) -> Result<CellRange, HostError> {
    Ok(CellRange {
        first_row: bounded_coordinate(i64::from(area.first_row) + rows, MAX_ROW)?,
        last_row: bounded_coordinate(i64::from(area.last_row) + rows, MAX_ROW)?,
        first_column: bounded_coordinate(i64::from(area.first_column) + columns, MAX_COLUMN)?,
        last_column: bounded_coordinate(i64::from(area.last_column) + columns, MAX_COLUMN)?,
    })
}

fn localized_vba_error(
    language: crate::shell::i18n::Language,
    number: i32,
) -> Option<&'static str> {
    if language != crate::shell::i18n::Language::Japanese {
        return None;
    }
    Some(match number {
        3 => "Return に対応する GoSub がありません。",
        5 => "プロシージャの呼び出し、または引数が不正です。",
        6 => "オーバーフローしました。",
        9 => "インデックスが有効範囲にありません。",
        10 => "この配列は固定されているか、または一時的にロックされています。",
        11 => "0 で除算しました。",
        13 => "型が一致しません。",
        14 => "文字列領域が不足しています。",
        20 => "エラーが発生していないときに Resume を実行することはできません。",
        28 => "スタック領域が不足しています。",
        35 => "Sub または Function が定義されていません。",
        91 => "オブジェクト変数または With ブロック変数が設定されていません。",
        92 => "For ループが初期化されていません。",
        93 => "パターン文字列が不正です。",
        94 => "Null の使い方が不正です。",
        424 => "オブジェクトが必要です。",
        429 => "ActiveX コンポーネントはオブジェクトを作成できません。",
        438 => "オブジェクトは、このプロパティまたはメソッドをサポートしていません。",
        449 => "引数は省略できません。",
        450 => "引数の数が一致していません。または不正なプロパティを指定しています。",
        _ => return None,
    })
}

fn range_fill_direction(name: &str, arguments: &[Value]) -> Result<Option<crate::fill::FillDirection>, HostError> {
    use crate::fill::FillDirection;
    let direction = match name {
        "filldown" => FillDirection::Down,
        "fillup" => FillDirection::Up,
        "fillleft" => FillDirection::Left,
        "fillright" => FillDirection::Right,
        _ => return Ok(None),
    };
    if !arguments.is_empty() {
        return Err(HostError::new(450, "Range fill takes no arguments"));
    }
    Ok(Some(direction))
}

fn requested_sheet_visibility(arguments: &[Value], value: &Value) -> Result<ibis_doc_model::SheetState, HostError> {
    use ibis_doc_model::SheetState;
    if !arguments.is_empty() {
        return Err(HostError::new(450, "Worksheet.Visible takes no arguments"));
    }
    let state = match value {
        Value::Boolean(true) => SheetState::Visible,
        Value::Boolean(false) => SheetState::Hidden,
        _ => match range_geometry_argument(Some(value))? {
            Some(-1) => SheetState::Visible,
            Some(0) => SheetState::Hidden,
            Some(2) => SheetState::VeryHidden,
            _ => return Err(HostError::new(1004, "Invalid worksheet visibility")),
        },
    };
    Ok(state)
}

fn worksheet_visibility(state: ibis_doc_model::SheetState) -> Value {
    Value::Long(match state {
        ibis_doc_model::SheetState::Visible => -1,
        ibis_doc_model::SheetState::Hidden => 0,
        ibis_doc_model::SheetState::VeryHidden => 2,
    })
}

fn workbook_library_constant(name: &str) -> Option<Value> {
    if let Some(value) = international::constant(name).or_else(|| application_environment::constant(name)).or_else(|| file_dialog::constant(name)) {
        return Some(Value::Long(value));
    }
    if let Some(value) = charts::constant(name).or_else(|| charts::labels::constant(name)).or_else(|| format_conditions::constant(name)).or_else(|| shapes::constant(name)).or_else(|| list_objects::totals::constant(name)) {
        return Some(Value::Long(value));
    }
    if let Some(format) = workbook_input::file_format_constant(name) {
        return Some(Value::Long(format));
    }
    if let Some((_, code, _)) = CELL_ERRORS.iter().find(|(symbol, _, _)| *symbol == name) {
        return Some(Value::Long(i32::from(*code)));
    }
    Some(match name {
        "xlworksheet" | "xlwbatworksheet" => Value::Long(-4167),
        "xlexcellinks" | "xllinktypeexcellinks" => Value::Long(workbook_links::EXCEL_LINKS),
        "xlsheetvisible" => Value::Long(-1),
        "xlsheethidden" => Value::Long(0),
        "xlsheetveryhidden" => Value::Long(2),
        "xlautoopen" => Value::Long(1),
        "xlautoclose" => Value::Long(2),
        "xlautoactivate" => Value::Long(3),
        "xlautodeactivate" => Value::Long(4),
        "xla1" => Value::Long(1),
        "xlr1c1" => Value::Long(-4150),
        "xlabsolute" => Value::Long(1),
        "xlabsrowrelcolumn" => Value::Long(2),
        "xlrelrowabscolumn" => Value::Long(3),
        "xlrelative" => Value::Long(4),
        "xldown" | "xlshiftdown" => Value::Long(XL_DOWN as i32),
        "xlup" | "xlshiftup" => Value::Long(XL_UP as i32),
        "xltoleft" | "xlshifttoleft" => Value::Long(XL_TO_LEFT as i32),
        "xltoright" | "xlshifttoright" => Value::Long(XL_TO_RIGHT as i32),
        "xlabove" | "xlsummaryabove" => Value::Long(0),
        "xlbelow" | "xlsummarybelow" => Value::Long(1),
        "xlleft" | "xlsummaryonleft" => Value::Long(-4131),
        "xlright" | "xlsummaryonright" => Value::Long(-4152),
        "xlformatfromleftorabove" => Value::Long(0),
        "xlformatfromrightorbelow" => Value::Long(1),
        "xlascending" | "xlyes" | "xlsorttextasnumbers" | "xlsortcolumns"
        | "xltoptobottom" | "xlpinyin" | "xlsortoncellcolor" => Value::Long(1),
        "xldescending" | "xlno" | "xlsortrows" | "xllefttoright" | "xlstroke"
        | "xlsortonfontcolor" => Value::Long(2),
        "xlguess" | "xlsortnormal" | "xlsortonvalues" => Value::Long(0),
        "xlsortonicon" => Value::Long(3),
        "xlsrcexternal" => Value::Long(0),
        "xlsrcrange" => Value::Long(1),
        "xlsrcxml" => Value::Long(2),
        "xlsrcquery" => Value::Long(3),
        "xlsrcmodel" => Value::Long(4),
        "xlcalculationautomatic" => Value::Long(XL_CALC_AUTOMATIC),
        "xlcalculationmanual" => Value::Long(XL_CALC_MANUAL),
        "xldone" => Value::Long(0),
        "xlcalculating" => Value::Long(1),
        "xlpending" => Value::Long(2),
        "xlnormalview" => Value::Long(workbook_window::NORMAL_VIEW),
        "xlpagebreakpreview" => Value::Long(workbook_window::PAGE_BREAK_PREVIEW),
        "xlpagelayoutview" => Value::Long(workbook_window::PAGE_LAYOUT_VIEW),
        "xltypepdf" | "xlqualitystandard" => Value::Long(0),
        "xltypexps" | "xlqualityminimum" => Value::Long(1),
        "xlcalculationsemiautomatic" => Value::Long(XL_CALC_SEMIAUTOMATIC),
        "xlnorestrictions" => Value::Long(protection::XL_NO_RESTRICTIONS),
        "xlunlockedcells" => Value::Long(protection::XL_UNLOCKED_CELLS),
        "xlnoselection" => Value::Long(protection::XL_NO_SELECTION),
        "xlrangevaluedefault" => Value::Long(10),
        "xlhidden" => Value::Long(0),
        "xlrowfield" => Value::Long(1),
        "xlcolumnfield" => Value::Long(2),
        "xlpagefield" => Value::Long(3),
        "xlaverage" => Value::Long(-4106),
        "xlcount" => Value::Long(-4112),
        "xlcountnums" => Value::Long(-4113),
        "xlmax" => Value::Long(-4136),
        "xlmin" => Value::Long(-4139),
        "xlproduct" => Value::Long(-4149),
        "xlstdev" => Value::Long(-4155),
        "xlstdevp" => Value::Long(-4156),
        "xlsum" => Value::Long(-4157),
        "xlvar" => Value::Long(-4164),
        "xlvarp" => Value::Long(-4165),
        "xldistinctcount" => Value::Long(11),
        "xlunknown" => Value::Long(1000),
        "xldatabase" => Value::Long(1),
        "xlpivottableversion12" => Value::Long(3),
        "xlpivottableversioncurrent" => Value::Long(-1),
        "xldatafield" => Value::Long(4),
        "xlformulas" => Value::Long(-4123),
        "xlvalues" => Value::Long(-4163),
        "xlcomments" | "xlnotes" => Value::Long(-4144),
        "xlcommentsthreaded" => Value::Long(-4184),
        "msopropertytypenumber" => Value::Long(1),
        "msopropertytypeboolean" => Value::Long(2),
        "msopropertytypedate" => Value::Long(3),
        "msopropertytypestring" => Value::Long(4),
        "msopropertytypefloat" => Value::Long(5),
        "xlwhole" | "xlbyrows" | "xlnext" => Value::Long(1),
        "xlpart" | "xlbycolumns" | "xlprevious" => Value::Long(2),
        "xlcelltypeconstants" | "xltextvalues" => Value::Long(2),
        "xlcelltypeblanks" | "xllogical" => Value::Long(4),
        "xlcelltypelastcell" => Value::Long(11),
        "xlcelltypevisible" => Value::Long(12),
        "xlerrors" => Value::Long(16),
        "xlnumbers" => Value::Long(1),
        "xlcelltypecomments" => Value::Long(-4144),
        "xlcelltypeformulas" => Value::Long(-4123),
        "xlcelltypeallformatconditions" => Value::Long(-4172),
        "xlcelltypesameformatconditions" => Value::Long(-4173),
        "xlcelltypeallvalidation" => Value::Long(-4174),
        "xlcelltypesamevalidation" => Value::Long(-4175),
        "xlcolorindexnone" => Value::Long(XL_COLOR_INDEX_NONE),
        "fmbuttonleft" | "fmshiftmask" => Value::Long(1),
        "fmbuttonright" | "fmctrlmask" => Value::Long(2),
        "fmbuttonmiddle" | "fmaltmask" => Value::Long(4),
        "fmspecialeffectflat" => Value::Long(0),
        "fmspecialeffectraised" => Value::Long(1),
        "fmspecialeffectsunken" => Value::Long(2),
        "fmspecialeffectetched" => Value::Long(3),
        "fmspecialeffectbump" => Value::Long(6),
        "fmstyledropdownlist" => Value::Integer(2),
        "fmstyledropdowncombo" => Value::Integer(0),
        "fmliststyleplain" => Value::Integer(0),
        "fmliststyleoption" => Value::Integer(1),
        "fmscrollactionnochange" => Value::Long(0),
        "fmscrollactionlineup" => Value::Long(1),
        "fmscrollactionlinedown" => Value::Long(2),
        "fmscrollactionpageup" => Value::Long(3),
        "fmscrollactionpagedown" => Value::Long(4),
        "fmscrollactionbegin" => Value::Long(5),
        "fmscrollactionend" => Value::Long(6),
        "fmscrollactionpropertychange" => Value::Long(8),
        "fmscrollactioncontrolrequest" => Value::Long(9),
        "fmscrollactionfocusrequest" => Value::Long(10),
        "fmscrollbarsnone" => Value::Long(0),
        "fmscrollbarshorizontal" => Value::Long(1),
        "fmscrollbarsvertical" => Value::Long(2),
        "fmscrollbarsboth" => Value::Long(3),
        "fmcycleallforms" => Value::Long(0),
        "fmcyclecurrentform" => Value::Long(2),
        "fmenterfieldbehaviorselectall" => Value::Long(0),
        "fmenterfieldbehaviorrecallselection" => Value::Long(1),
        "fmmultiselectsingle" => Value::Integer(0),
        "fmmultiselectmulti" => Value::Integer(1),
        "fmmultiselectextended" => Value::Integer(2),
        "fmbackstyletransparent" | "fmborderstylenone" => Value::Long(0),
        "fmbackstyleopaque" | "fmborderstylesingle" => Value::Long(1),
        key if key.starts_with("fmpictureposition") => {
            let suffix = key.strip_prefix("fmpictureposition")?;
            let index = ["lefttop", "leftcenter", "leftbottom", "righttop", "rightcenter",
                "rightbottom", "aboveleft", "abovecenter", "aboveright", "belowleft",
                "belowcenter", "belowright", "center"].iter().position(|&name| name == suffix)?;
            Value::Long(index as i32)
        }
        "fmpicturesizemodeclip" | "fmpicturealignmenttopleft" => Value::Integer(0),
        "fmpicturesizemodestretch" | "fmpicturealignmenttopright" => Value::Integer(1),
        "fmpicturealignmentcenter" => Value::Integer(2),
        "fmpicturesizemodezoom" | "fmpicturealignmentbottomleft" => Value::Integer(3),
        "fmpicturealignmentbottomright" => Value::Integer(4),
        "fmtextalignleft" => Value::Long(FormTextAlign::Left as i32),
        "fmtextaligncenter" => Value::Long(FormTextAlign::Center as i32),
        "fmtextalignright" => Value::Long(FormTextAlign::Right as i32),
        "fmtaborientationtop" | "fmtabstyletabs" => Value::Integer(0),
        "fmtaborientationbottom" | "fmtabstylebuttons" => Value::Integer(1),
        "fmtaborientationleft" | "fmtabstylenone" => Value::Integer(2),
        "fmtaborientationright" => Value::Integer(3),
        _ if let Some(value) = tab_strip::transition_constant(name) => Value::Long(value),
        _ if let Some(value) = auto_filter::constant(name) => Value::Long(value),
        _ if let Some(value) = borders::constant(name) => Value::Long(value),
        _ if let Some(value) = validation::constant(name) => Value::Long(value),
        _ if let Some(value) = range_clipboard::constant(name) => Value::Long(value),
        _ if let Some(value) = range_autofill::constant(name) => Value::Long(value),
        _ if let Some(value) = page_setup::constant(name) => Value::Long(value),
        _ if let Some(value) = range_text_columns::constant(name) => Value::Long(value),
        _ if let Some(value) = range_format::format_constant(name) => Value::Long(value),
        "xlreplaceformula" => Value::Long(0),
        "xlreplaceformula2" => Value::Long(1),
        "xlcreatorcode" => Value::Long(XL_CREATOR_CODE),
        _ if let Some((_, value, _)) = XL_THEME_COLORS.iter().find(|entry| entry.0 == name) => {
            Value::Long(i32::from(*value))
        }
        _ if let Some((_, value, _)) = XL_UNDERLINES.iter().find(|entry| entry.0 == name) => {
            Value::Long(*value)
        }
        _ if name.starts_with("xl") => {
            let code = ["XlChartType", "Constants", "XlLineStyle", "XlHAlign", "XlVAlign",
                "XlOrientation", "XlUnderlineStyle", "XlPattern"]
                .into_iter()
                .find_map(|kind| crate::vba_inspector::portable_excel_enum_member(kind, name))?;
            Value::Long(code)
        }
        _ => return None,
    })
}

fn qualified_library_constant(library: &str, name: &str) -> Option<Value> {
    match library {
        "excel" => {
            if let Some((enumeration, member)) = name.split_once('.') {
                return crate::vba_inspector::portable_excel_enum_member(enumeration, member)
                    .map(Value::Long);
            }
            if name.starts_with("xl") {
                return workbook_library_constant(name);
            }
            None
        }
        "msforms" if name.starts_with("fm") => workbook_library_constant(name),
        "office" if name.starts_with("msopropertytype") => workbook_library_constant(name),
        "office" => shapes::constant(name).map(Value::Long),
        _ => None,
    }
}

pub(crate) fn workbook_compile_bindings() -> ProjectConstants {
    ProjectConstants::default().with_library_lookup(|name| {
        if let Some((library, member)) = name.split_once('.') {
            qualified_library_constant(library, member)
        } else {
            workbook_library_constant(name)
        }
    })
}

impl Host for WorksheetHost<'_> {
    fn worksheet_international(&self, index: i32) -> Option<Value> {
        self.ranges.number_separators.international(self, index)
    }

    #[cfg(windows)]
    fn call_declared_procedure(
        &mut self, library: &str, entry: &str, arguments: &mut [Value], by_ref: &[bool],
    ) -> Result<(Value, i32), HostError> {
        native_declare::invoke(library, entry, arguments, by_ref)
    }

    #[cfg(test)]
    fn comparison_locale(&self) -> Option<&str> {
        self.ranges.regional_test_profile.map(|(locale, _)| locale)
    }

    #[cfg(test)]
    fn windows_format_conventions(&self) -> bool {
        self.ranges
            .regional_test_profile
            .map_or(cfg!(windows), |(_, windows_formats)| windows_formats)
    }

    #[cfg(not(target_family = "wasm"))]
    fn open_sequential_input(
        &mut self,
        path: &str,
    ) -> Result<ibis_vba::SequentialInput, HostError> {
        workbook_input::open(self.book_path.as_deref(), path)
    }

    #[cfg(not(target_family = "wasm"))]
    fn file_modified_time(&mut self, path: &str) -> Result<std::time::SystemTime, HostError> {
        workbook_input::modified_time(self.book_path.as_deref(), path)
    }

    #[cfg(not(target_family = "wasm"))]
    fn create_file_output(&mut self, path: &str, readable: bool) -> Result<std::fs::File, HostError> {
        if self.debugger.is_some() {
            return Err(HostError::new(70, "Workbook copy debugging does not create output files"));
        }
        workbook_input::create_output(self.book_path.as_deref(), path, readable)
    }

    #[cfg(not(target_family = "wasm"))]
    fn append_file_output(&mut self, path: &str) -> Result<std::fs::File, HostError> {
        if self.debugger.is_some() {
            return Err(HostError::new(70, "Workbook copy debugging does not change output files"));
        }
        workbook_input::append_output(self.book_path.as_deref(), path)
    }

    #[cfg(not(target_family = "wasm"))]
    fn copy_file(&mut self, source: &str, destination: &str, limit: u32) -> Result<u32, HostError> {
        if self.debugger.is_some() {
            return Err(HostError::new(70, "Workbook copy debugging does not copy output files"));
        }
        workbook_input::copy_file(self.book_path.as_deref(), source, destination, limit)
    }

    #[cfg(not(target_family = "wasm"))]
    fn program_settings(&mut self, app: &str, section: &str) -> Result<Vec<(String, String)>, HostError> {
        program_settings::Store::user()?.read(app, section)
    }

    #[cfg(not(target_family = "wasm"))]
    fn save_program_setting(&mut self, app: &str, section: &str, key: &str, value: &str) -> Result<(), HostError> {
        if self.debugger.is_some() {
            return Err(HostError::new(70, "Workbook copy debugging does not change program settings"));
        }
        program_settings::Store::user()?.save(app, section, key, value)
    }

    #[cfg(not(target_family = "wasm"))]
    fn delete_program_settings(&mut self, app: &str, section: &str, key: Option<&str>) -> Result<(), HostError> {
        if self.debugger.is_some() {
            return Err(HostError::new(70, "Workbook copy debugging does not change program settings"));
        }
        program_settings::Store::user()?.delete(app, section, key)
    }

    #[cfg(not(target_family = "wasm"))]
    fn file_attributes(&mut self, path: &str) -> Result<i16, HostError> {
        workbook_input::attributes(self.book_path.as_deref(), path)
    }

    #[cfg(not(target_family = "wasm"))]
    fn matching_files(&mut self, pattern: &str, attributes: i32) -> Result<Vec<String>, HostError> {
        workbook_input::matching_files(self.book_path.as_deref(), pattern, attributes)
    }

    fn builtin_error_description(&self, number: i32) -> Option<&str> {
        localized_vba_error(crate::shell::i18n::language(), number)
    }

    fn input_box(
        &mut self,
        request: ibis_vba::InputBoxRequest,
    ) -> Result<Option<String>, HostError> {
        self.request_input_box(request, false)
    }

    fn message_box(
        &mut self,
        request: ibis_vba::MessageBoxRequest,
    ) -> Result<ibis_vba::MessageBoxResult, HostError> {
        self.dialogs
            .as_deref_mut()
            .ok_or_else(|| HostError::new(5, "VBA MsgBox is unavailable in this host"))?
            .message_box(request)
    }

    fn debugger(&mut self) -> Option<&mut dyn ibis_vba::Debugger> {
        self.debugger
            .as_mut()
            .or(self.observer.as_mut())
            .map(|debugger| &mut **debugger as &mut dyn ibis_vba::Debugger)
    }

    fn load_project_form(&mut self, instance: u64, name: &str, lifetime: &Arc<()>) -> Result<(), HostError> {
        self.ranges.program_forms.load(instance, name, lifetime, self.staged.presentation(), self.active_worksheet)
    }

    fn unload_project_form(&mut self, instance: u64) {
        self.ranges.program_forms.unload(instance);
    }

    fn project_form_member(
        &mut self, instance: u64, name: &str, arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        self.with_program_form(instance, |host| {
            if !matches!(name, "hide" | "controls" | "scroll") && !arguments.is_empty() {
                return Ok(None);
            }
            host.form_member(FORM_OBJECT, name, arguments)
        }).and_then(|value| self.ranges.program_forms.wrap(instance, value))
    }

    fn set_project_form_member(
        &mut self, instance: u64, name: &str, arguments: &[Value], value: Value,
    ) -> Result<bool, HostError> {
        if name == "showmodal" {
            return Err(HostError::new(383, "UserForm.ShowModal is read-only at run time"));
        }
        if !matches!(name, "caption" | "tag" | "width" | "height" | "cycle"
            | "picture" | "picturealignment" | "picturesizemode" | "picturetiling")
            && form_viewport::ScrollProperty::named(name).is_none()
        {
            return Ok(false);
        }
        self.with_program_form(instance, |host| {
            host.set_form_member(FORM_OBJECT, name, arguments, value)
        }).map(|()| true)
    }

    fn show_project_form(&mut self, instance: u64, modal: bool) -> Result<(), HostError> {
        let supported = if modal {
            self.dialogs.as_deref().is_some_and(DebugDialogs::supports_modal_form)
        } else {
            self.ranges.allow_modeless_forms && self.debugger.is_none()
        };
        if !supported {
            return Err(HostError::new(5, "This macro execution does not have a compatible form window"));
        }
        self.with_program_form(instance, |host| {
            let form = host.form.as_deref_mut().ok_or_else(|| HostError::new(91, "The UserForm is unloaded"))?;
            if !form.visibility.visible() {
                form.visibility.modeless = !modal;
                form.visibility.activation_pending = !modal;
            }
            form.visibility.hide_requested = false;
            form.visibility.active = true;
            Ok(())
        })
    }

    fn project_form_visible(&self, instance: u64) -> bool {
        self.ranges.program_forms.visible(instance)
    }

    fn project_form_manages_focus(&self, instance: u64) -> bool {
        self.ranges.program_forms.is_modeless(instance)
    }

    fn project_form_activation_pending(&self, instance: u64) -> bool {
        self.ranges.program_forms.activation_pending(instance)
    }

    fn wait_project_form_action(&mut self, instance: u64) -> Result<bool, HostError> {
        self.modal_program_form_action(instance)
    }

    fn project_form_event(&self, event: &HostEvent) -> Option<u64> {
        program_forms::Registry::event_instance(event)
    }

    fn end_project(&mut self) {
        self.pending_events.clear();
        self.ranges.volatile_formulas.clear();
        self.form_scroll_callbacks.clear();
        self.ranges.program_forms.clear_instances();
        self.ranges.pictures.clear();
        self.ranges.picture_pixels = 0;
        if let Some(form) = self.form.as_mut() {
            form.close_requested = true;
            form.abrupt_end = true;
        }
    }

    fn take_pending_events(&mut self) -> Vec<HostEvent> {
        if self.calculating_project.is_some() {
            return Vec::new();
        }
        std::mem::take(&mut self.pending_events)
    }

    fn pending_project_calculation(&self) -> bool {
        !self.project_edits.is_empty() && self.calculating_project.is_none()
    }

    fn select_project_cell(&mut self, index: usize) {
        if let Some(plan) = &mut self.calculating_project {
            plan.current = index;
        }
    }

    fn set_auto_macro_context(&mut self, active: bool) -> bool {
        std::mem::replace(&mut self.auto_macro_context, active)
    }

    fn row_major_project_calculation(
        &mut self, receiver: ObjectHandle, functions: &[&str],
    ) -> Result<Vec<(ObjectHandle, String)>, HostError> {
        if self.calculating_project.is_some() {
            return Err(HostError::new(1004, "Cannot recalculate from a worksheet function"));
        }
        if self.range(receiver).is_ok_and(|range| range.view != RangeView::Areas) {
            return self.begin_calculated_cells(Some(receiver), functions, true);
        }
        Ok(Vec::new())
    }

    fn project_calculation(
        &mut self, receiver: Option<ObjectHandle>, functions: &[&str],
    ) -> Result<Vec<(ObjectHandle, String)>, HostError> {
        self.begin_calculated_cells(receiver, functions, false)
    }

    fn finish_project_calculation(&mut self, results: Vec<Option<Value>>) -> Result<Vec<(ObjectHandle, String)>, HostError> {
        self.commit_calculated_cells(results)
    }

    fn plan_evaluated_expression(
        &mut self,
        receiver: Option<ObjectHandle>,
        arguments: &[Value],
        resolve: &mut dyn FnMut(&str) -> Option<usize>,
        emit: &mut dyn FnMut(usize, Vec<Option<Value>>),
        operation: &mut dyn FnMut(&'static str, Vec<Option<Value>>),
    ) -> Result<(), HostError> {
        let sheet = match receiver {
            None => self.worksheet,
            Some(APPLICATION_OBJECT) => self.active_worksheet,
            Some(object) => {
                let Some(sheet) = self.bound_worksheet(object) else { return Ok(()) };
                sheet
            }
        };
        self.project_formula_calls(sheet, arguments, resolve, emit, operation)
    }

    fn evaluate_operation(
        &mut self,
        receiver: Option<ObjectHandle>,
        operator: &str,
        arguments: &[Value],
    ) -> Result<Value, HostError> {
        let sheet = match receiver {
            None => self.worksheet,
            Some(APPLICATION_OBJECT) => self.active_worksheet,
            Some(object) => self.bound_worksheet(object)
                .ok_or_else(|| HostError::new(1004, "Evaluate worksheet is unavailable"))?,
        };
        self.project_formula_operation(sheet, operator, arguments)
    }

    fn application_run_receiver(&self) -> Option<ObjectHandle> {
        Some(APPLICATION_OBJECT)
    }

    fn unresolved_project_call(
        &mut self, qualifier: Option<&str>, name: &str, arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        self.invoke_unqualified_addin(qualifier, name, arguments)
    }

    fn named_project_call(
        &mut self, object: ObjectHandle, member: &str, arguments: &[Value],
    ) -> Result<Option<(String, usize)>, HostError> {
        if object != APPLICATION_OBJECT || member != "run" {
            return Ok(None);
        }
        if arguments.len() > 31 {
            return Err(HostError::new(450, "Application.Run takes a macro and up to 30 arguments"));
        }
        let Some(Value::Text(specification)) = arguments.first() else {
            return Err(HostError::new(1004, "Cannot run the specified VBA macro"));
        };
        if let Some((book, _)) = addins::split_macro(specification)
            && !book.eq_ignore_ascii_case(&self.book_name)
        {
            return Ok(None);
        }
        self.local_macro_name(specification).map(|target| Some((target.to_owned(), 1)))
    }

    fn project_entry_for_member(
        &mut self,
        object: ObjectHandle,
        member: &str,
        arguments: &[Value],
    ) -> Result<Option<&'static str>, HostError> {
        if object != WORKBOOK_OBJECT || member != "runautomacros" {
            return Ok(None);
        }
        let selector = match arguments {
            [] | [Value::Missing] => {
                return Err(HostError::new(449, "RunAutoMacros requires Which"));
            }
            [value] => value
                .clone()
                .into_long()
                .map_err(|(code, message)| HostError::new(code, message))?,
            _ => return Err(HostError::new(450, "RunAutoMacros takes one argument")),
        };
        match selector {
            1 => {
                self.ranges.skip_legacy_auto_close = true;
                Ok(Some("Auto_Open"))
            }
            2 => {
                // Excel alternates the explicit close dispatch, including when a
                // close macro calls RunAutoMacros recursively.
                let pending = self.ranges.skip_legacy_auto_close;
                self.ranges.skip_legacy_auto_close = !pending;
                Ok((!pending).then_some("Auto_Close"))
            }
            3 | 4 => {
                // The activation selectors clear close suppression. Excel leaves
                // ordinary VBA Subs named Auto_Activate/Auto_Deactivate untouched.
                self.ranges.skip_legacy_auto_close = false;
                Ok(None)
            }
            _ => Err(HostError::new(1004, "Invalid RunAutoMacros selector")),
        }
    }

    fn event_connection_point<'a>(&self, event: &'a HostEvent) -> Option<(ObjectHandle, &'a str)> {
        if event.route.is_some() {
            return None;
        }
        event.procedure.strip_prefix("Application_").map(|name| (APPLICATION_OBJECT, name))
    }

    fn writable_connection_argument(&self, event: &HostEvent) -> Option<usize> {
        match event.procedure.as_str() {
            "Application_WorkbookBeforeClose" | "Application_WorkbookBeforePrint" => Some(1),
            "Application_WorkbookBeforeSave" | "Application_SheetBeforeRightClick"
            | "Application_SheetBeforeDoubleClick" => Some(2),
            _ => None,
        }
    }

    fn finish_connection_argument(&mut self, _: &HostEvent, value: Value) {
        if let Value::Boolean(cancel) = value {
            self.application_cancel = Some(cancel);
        }
    }

    fn prepare_event(&mut self, event: &HostEvent) -> Result<bool, HostError> {
        if event.route == Some(MANUAL_MACRO_ROUTE)
            && event.context.is_none()
            && event.procedure.ends_with("_Click")
            && self.form.as_ref().is_some_and(|form| form.close_requested)
        {
            return Ok(false);
        }
        if let Some(index) = form_controls::detached_event_index(event) {
            // RemoveControl receives the detached control as a read-only argument.
            self.removed_control_events.push(index);
            return Ok(true);
        }
        if event.procedure == DELETE_WORKSHEET && event.route.is_none() {
            let sheet = event
                .context
                .map(SlideId)
                .ok_or_else(|| HostError::new(1004, "Missing worksheet deletion target"))?;
            self.finish_worksheet_delete(sheet)?;
            return Ok(false);
        }
        if event.procedure != GOTO_SELECTION || event.route.is_some() {
            return Ok(self.enter_event(event));
        }
        let [Value::Object(handle), Value::Boolean(scroll), previous] = event.arguments.as_slice()
        else {
            return Err(HostError::new(13, "Invalid Goto destination"));
        };
        let range = self.range(*handle)?;
        if self.selection.is_none() && self.active_worksheet == range.worksheet {
            self.switch_worksheet(range.worksheet);
        }
        self.select_range(range.worksheet, &range.areas)?;
        self.remember_goto_origin(previous.clone());
        if let Some(selection) = &mut self.selection {
            selection.goto_scroll = Some(*scroll);
        }
        self.last_goto = Some(*handle);
        Ok(false)
    }

    fn enter_event(&mut self, event: &HostEvent) -> bool {
        let Some(worksheet) = event.context.map(SlideId) else {
            return true;
        };
        if event.procedure == SWITCH_WORKSHEET && event.route.is_none() {
            self.switch_worksheet(worksheet);
            return false;
        }
        // Excel delivers the workbook callback for an already queued selection,
        // even when its worksheet handler disables subsequent events.
        let queued_selection = event.route == Some(WORKBOOK_EVENT_ROUTE)
            && event.procedure == "Workbook_SheetSelectionChange";
        if !*self.events_enabled && !queued_selection {
            return false;
        }
        if is_before_delete(&event.procedure) {
            self.deleting.insert(worksheet);
        }
        self.event_scopes.push((self.worksheet, self.me));
        self.worksheet = if event.route == Some(WORKBOOK_EVENT_ROUTE) || self.event_connection_point(event).is_some() {
            self.active_worksheet
        } else {
            worksheet
        };
        self.me = if self.event_connection_point(event).is_some() {
            None
        } else if event.route == Some(WORKBOOK_EVENT_ROUTE) {
            Some(WORKBOOK_OBJECT)
        } else {
            Some(self.worksheet_object(worksheet))
        };
        true
    }

    fn finish_event(&mut self, event: &HostEvent, succeeded: bool) {
        if !self.finish_form_scroll(event, succeeded)
            && program_forms::Registry::event_instance(event).is_none()
        {
            self.leave_event(event);
        }
    }

    fn finish_project_form_event(
        &mut self, event: &HostEvent, succeeded: bool,
    ) -> Result<(), HostError> {
        self.finish_event(event, succeeded);
        self.finish_program_form_key(event, succeeded)?;
        self.finish_program_form_focus(event, succeeded)
    }

    fn leave_event(&mut self, event: &HostEvent) {
        if form_controls::detached_event_index(event).is_some() {
            self.removed_control_events.pop();
            return;
        }
        if event.context.is_some()
            && let Some((worksheet, me)) = self.event_scopes.pop()
        {
            self.worksheet = if me.is_none() || me == Some(WORKBOOK_OBJECT) {
                self.active_worksheet
            } else {
                worksheet
            };
            self.me = me;
        }
        if is_before_delete(&event.procedure)
            && let Some(worksheet) = event.context.map(SlideId)
        {
            self.deleting.remove(&worksheet);
        }
    }

    fn object_type(&self, object: ObjectHandle) -> Option<&'static str> {
        if let Some(class) = file_dialog::FileDialogs::object_type(object) {
            return Some(class);
        }
        if let Some(class) = self.ranges.characters.object_type(object) {
            return Some(class);
        }
        if self.form_font_owner(object).is_some() {
            return Some("StdFont");
        }
        if let Some(class) = self.ranges.opened_workbooks.class(object) {
            return Some(class);
        }
        if self.ranges.file_system_objects.contains(object) {
            return Some("FileSystemObject");
        }
        if self.ranges.file_system_objects.stream_index(object).is_some() {
            return Some("TextStream");
        }
        if self.ranges.file_system_objects.file_index(object).is_some() {
            return Some("File");
        }
        if let Some(class) = self.ranges.file_system_objects.folder_object_type(object) {
            return Some(class);
        }
        if self.header_footer_picture_object(object).is_some() {
            return Some("Graphic");
        }
        if let Some(caller) = self.caller.as_ref()
            && let Some(target) = caller.target(object)
        {
            return caller.host.object_type(target);
        }
        if object == addins::COLLECTION {
            return Some("AddIns");
        }
        if addins::index(object).is_some() {
            return Some("AddIn");
        }
        if let Ok(Some(target)) = self.ranges.program_forms.target(object) {
            return self.ranges.program_forms.object_type(target);
        }
        if self.ranges.pictures.contains_key(&object.0) {
            return Some("Picture");
        }
        if let Some((_, kind)) = self.filter_object(object) {
            return Some(match kind {
                auto_filter::FilterObject::AutoFilter => "AutoFilter",
                auto_filter::FilterObject::Filters => "Filters",
                auto_filter::FilterObject::Field(_) => "Filter",
            });
        }
        if let Some(sort) = self.ranges.sorts.find(object) {
            return Some(sort.class());
        }
        if let Some(pivot) = self.ranges.pivots.get(object) {
            return Some(pivot.class());
        }
        if let Some(shape) = self.ranges.shapes.get(object) {
            return Some(shape.class());
        }
        if let Some(class) = find_format::object_type(object) {
            return Some(class);
        }
        if matches!(object, document_properties::COLLECTION | document_properties::BUILTINS) {
            return Some("DocumentProperties");
        }
        if document_properties::property_index(object).is_some()
            || document_properties::builtin_index(object).is_some() {
            return Some("DocumentProperty");
        }
        if is_return_integer(object) {
            return Some("ReturnInteger");
        }
        if program_forms::is_return_boolean(object) {
            return Some("ReturnBoolean");
        }
        if form_viewport::is_return_single(object) {
            return Some("ReturnSingle");
        }

        let tab_owner = tab_strip::collection(object)
            .or_else(|| tab_strip::tab(object).map(|(owner, _)| owner));
        if tab_owner.is_some_and(|index| {
            self.form
                .as_ref()
                .and_then(|form| form.controls.get(index))
                .is_some_and(|control| control.kind == ControlKind::MultiPage)
        }) {
            return Some(if tab_strip::collection(object).is_some() {
                "Pages"
            } else {
                "Page"
            });
        }
        if let Some(kind) = tab_strip::object_type(object) {
            return Some(kind);
        }
        #[cfg(windows)]
        if let Some(name) = self.ranges.automation.type_name(object) {
            return Some(name);
        }
        if object == FORM_OBJECT && self.form.is_some() {
            Some("UserForm")
        } else if let Some(index) = self.form_control_index(object) {
            self.form
                .as_ref()
                .map(|form| form.controls[index].kind.class_name())
        } else if self.control_collection_parent(object).is_some() {
            Some("Controls")
        } else if object == APPLICATION_OBJECT {
            Some("Application")
        } else if object == WORKSHEET_FUNCTION_OBJECT {
            Some("WorksheetFunction")
        } else if object == WORKBOOK_OBJECT {
            Some("Workbook")
        } else if object == WORKBOOKS_OBJECT {
            Some("Workbooks")
        } else if object == WINDOWS_OBJECT {
            Some("Windows")
        } else if object == WINDOW_OBJECT {
            Some("Window")
        } else if object == WORKSHEETS_OBJECT {
            Some("Worksheets")
        } else if object == SHEETS_OBJECT {
            Some("Sheets")
        } else if self.names_scope(object).is_some() {
            Some("Names")
        } else if self.name_key(object).is_some() {
            Some("Name")
        } else if self.ranges.notes.key(object).is_some() {
            Some("Comment")
        } else if self.comments_worksheet(object).is_some() {
            Some("Comments")
        } else if let Some(thread) = self.ranges.threads.get(object) {
            Some(thread.class())
        } else if self.hyperlinks_scope(object).is_some() {
            Some("Hyperlinks")
        } else if self.hyperlink_range(object).is_some() {
            Some("Hyperlink")
        } else if self.list_objects_sheet(object).is_some() {
            Some("ListObjects")
        } else if self.ranges.tables.key(object).is_some() {
            Some("ListObject")
        } else if let Some(part) = self.ranges.tables.parts.part(object) {
            Some(part.kind.class())
        } else if let Some(kind) = self.chart_type(object) {
            Some(kind)
        } else if let Some(condition) = ConditionObject::decode(object) {
            Some(self.condition_class(condition))
        } else if range_format::display_format_range(object).is_some() {
            Some("DisplayFormat")
        } else if let Some((kind, _, _)) = RangeFormat::from_object(object) {
            Some(kind.name())
        } else if let Some(borders) = Borders::from_object(object) {
            Some(borders.name())
        } else if validation::from_object(object).is_some() {
            Some("Validation")
        } else if self.edit_ranges_sheet(object).is_some() {
            Some("AllowEditRanges")
        } else if self.ranges.edit_ranges.contains(object) {
            Some("AllowEditRange")
        } else if self.worksheet_from_protection(object).is_some() {
            Some("Protection")
        } else if self.worksheet_tab_sheet(object).is_some() {
            Some("Tab")
        } else if self.outline_worksheet(object).is_some() {
            Some("Outline")
        } else if self.page_setup_worksheet(object).is_some() {
            Some("PageSetup")
        } else if let Some(page) = self.print_page_object(object) {
            Some(page.class())
        } else if self.bound_worksheet(object).is_some() {
            Some("Worksheet")
        } else {
            self.range(object).ok().map(|range| {
                if range.view == RangeView::Areas {
                    "Areas"
                } else {
                    "Range"
                }
            })
        }
    }

    fn is_document_module(&self, name: &str) -> bool {
        self.document_class(name).is_some()
    }

    fn object_type_name(&self, object: ObjectHandle) -> Option<&str> {
        if object == FORM_OBJECT {
            return self.form.as_ref().map(|form| form.name.as_str());
        }
        self.object_type(object)
    }

    fn object_supports_type(&self, object: ObjectHandle, class: &str) -> bool {
        #[cfg(windows)]
        if self.ranges.automation.supports_xml_type(object, class) {
            return true;
        }
        if object == FORM_OBJECT && self.form.as_ref().is_some_and(|form| form.name.eq_ignore_ascii_case(class)) {
            return true;
        }
        if class.eq_ignore_ascii_case("excel.tab") {
            return self.worksheet_tab_sheet(object).is_some();
        }
        if class.eq_ignore_ascii_case("msforms.tab") {
            return self.worksheet_tab_sheet(object).is_none()
                && self.object_type(object) == Some("Tab");
        }
        if class.eq_ignore_ascii_case("excel.page") {
            return self
                .print_page_object(object)
                .is_some_and(|page| page.is_page());
        }
        if class.eq_ignore_ascii_case("msforms.page") {
            return self.print_page_object(object).is_none()
                && self.object_type(object) == Some("Page");
        }
        if class.eq_ignore_ascii_case("control") {
            if let Ok(Some(target)) = self.ranges.program_forms.target(object) {
                return self.ranges.program_forms.control(target)
                    .is_some_and(|control| control.kind != ControlKind::Page);
            }
            return self.form_control_index(object).is_some_and(|index| {
                self.form.as_ref().unwrap().controls[index].kind != ControlKind::Page
            });
        }
        self.object_type(object)
            .is_some_and(|actual| actual.eq_ignore_ascii_case(class))
    }

    fn library_constant(&self, library: &str, name: &str) -> Option<Value> {
        qualified_library_constant(library, name).or_else(|| {
            self.reference_constants
                .get(&format!("{library}.{name}"))
                .copied()
                .map(Value::Long)
        })
    }

    fn library_enum_constant(&self, library: &str, enumeration: &str, name: &str) -> Option<Value> {
        let member = format!("{enumeration}.{name}");
        self.reference_constants
            .get(&format!("{library}.{member}"))
            .copied()
            .map(Value::Long)
            .or_else(|| qualified_library_constant(library, &member))
    }

    fn has_library_function(&self, qualifier: &str, module: Option<&str>, name: &str) -> bool {
        name == "loadpicture" && matches!((qualifier, module),
            ("stdole", None | Some("stdfunctions")) | ("stdfunctions", None))
    }

    fn global_parameters(&self, name: &str) -> &'static [&'static str] {
        if name == "run" { return self.member_parameters(APPLICATION_OBJECT, name); }

        match name {
            "loadpicture" => &LOAD_PICTURE_PARAMETERS,
            "inchestopoints" => &["inches"],
            "centimeterstopoints" => &["centimeters"],
            "range" => &["cell1", "cell2"],
            "cells" => &["rowindex", "columnindex"],
            "rows" | "columns" => &["rowindex"],
            "worksheets" | "sheets" | "workbooks" | "windows" | "addins" => &["index"],
            "names" => &["index"],
            "convertformula" => convert_formula::PARAMETERS,
            "evaluate" => &["name"],
            "intersect" | "union" => &RANGE_COMBINATION_PARAMETERS,
            "goto" => &["reference", "scroll"],
            "previousselections" | "caller" => &["index"],
            "volatile" => &["volatile"],
            _ => &[],
        }
    }

    fn global(&mut self, name: &str, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        if self.calculating_project.is_some() && !matches!(name, "volatile" | "caller" | "range" | "cells" | "rows" | "columns" | "application" | "worksheetfunction" | "worksheets" | "activesheet" | "thisworkbook") {
            return Err(HostError::new(1004, "Unsupported operation in a worksheet function"));
        }
        if arguments.is_empty()
            && let Some(value) = workbook_library_constant(name)
                .or_else(|| self.reference_constants.get(name).copied().map(Value::Long))
        {
            return Ok(Some(value));
        }
        if let Some(caller) = &mut self.caller
            && addins::uses_caller(name)
        {
            return caller.global(name, arguments);
        }
        if self.ranges.isolated_addin && matches!(name,
            "activeworkbook" | "activesheet" | "range" | "cells" | "rows" | "columns"
            | "selection" | "activecell" | "worksheets" | "sheets" | "names"
        ) {
            return Err(HostError::new(1004, "The caller workbook is unavailable to an isolated add-in"));
        }
        if let Some(book) = self.ranges.opened_workbooks.active {
            match (name, arguments) {
                ("activeworkbook", []) => return Ok(Some(Value::Object(book))),
                ("activesheet" | "worksheets" | "sheets" | "names", _) => {
                    return self.member(book, name, arguments);
                }
                ("activecell" | "selection", []) => {
                    return self.ranges.opened_workbooks.selection(book, name == "activecell").map(Some);
                }
                ("range" | "cells" | "rows" | "columns" | "evaluate", _)
                    if self.me.is_none() || self.me == Some(WORKBOOK_OBJECT) =>
                {
                    return self.external_active_range(book, name, arguments);
                }
                ("activewindow", _) => {
                    return Err(HostError::new(1004, "Unavailable in a read-only external window"));
                }
                _ => {}
            }
        }
        match (name, arguments) {
            #[cfg(windows)]
            ("environ", [selector]) => windows_environment(selector).map(Some),
            ("loadpicture", args) => self.load_picture(args),
            ("createobject", arguments) => self.create_automation_object(arguments),
            ("getobject", arguments) => self.get_automation_object(arguments),
            ("calculate" | "calculatefull" | "calculatefullrebuild", []) => {
                let command = if name == "calculatefullrebuild" {
                    SheetCommand::CalculateFullRebuild
                } else {
                    SheetCommand::CalculateNow
                };
                self.execute_recalculating(command)?;
                self.refresh_added_links(None)?;
                Ok(Some(Value::Empty))
            }
            ("calculate" | "calculatefull" | "calculatefullrebuild", _) => Err(HostError::new(
                450,
                "Application calculation methods take no arguments",
            )),
            ("calculationstate", []) => {
                let presentation = self.staged.presentation();
                let pending = presentation.slides.iter()
                    .filter_map(ibis_doc_model::sheet_calc::sheet_of_slide)
                    .any(|sheet| sheet.has_pending_calculation())
                    || presentation.workbook.iter().flat_map(|book| &book.sheets)
                        .filter_map(|sheet| sheet.hidden.as_deref())
                        .any(|sheet| sheet.has_pending_calculation());
                Ok(Some(Value::Long(if pending { 2 } else { 0 })))
            }
            ("calculationstate", _) => Err(HostError::new(450, "CalculationState takes no arguments")),
            ("worksheetfunction", []) => Ok(Some(Value::Object(WORKSHEET_FUNCTION_OBJECT))),
            ("inchestopoints" | "centimeterstopoints", arguments) => {
                page_setup::measurement(name, arguments)
            }
            ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
            ("activecell" | "selection", []) => self.active_selection(name == "activecell"),
            ("thisworkbook" | "activeworkbook", []) => Ok(Some(Value::Object(WORKBOOK_OBJECT))),
            ("worksheets", arguments) => self.worksheets(arguments),
            ("sheets", arguments) => self.sheet_tabs(arguments),
            ("workbooks", arguments) => self.workbooks(arguments),
            ("addins", arguments) => self.addin_collection(arguments),
            ("windows", arguments) => self.windows(arguments),
            ("activewindow", []) => self.active_workbook_window(),
            ("names", arguments) => self.names(None, arguments),
            ("convertformula", arguments) => self.convert_formula(arguments).map(Some),
            ("evaluate", arguments) => self.evaluate(self.worksheet, arguments),
            ("intersect", arguments) => self.intersect(arguments),
            ("union", arguments) => self.union(arguments),
            ("goto", arguments) => self.goto_selection(arguments),
            ("volatile", _) => self.application_volatile(arguments),
            ("caller", _) => self.application_caller(arguments),
            ("previousselections", arguments) => self.previous_selections(arguments),
            ("me", []) if self.me.is_some() => Ok(self.me.map(Value::Object)),
            ("me", []) if self.form.is_some() => Ok(Some(Value::Object(FORM_OBJECT))),
            ("hide", arguments) if self.form.is_some() => self.form_member(FORM_OBJECT, name, arguments),
            ("unload", [Value::Object(FORM_OBJECT)])
                if self.event_scopes.is_empty() && self.form.is_some() =>
            {
                if let Some(form) = &mut self.form {
                    form.close_requested = true;
                }
                Ok(Some(Value::Empty))
            }
            ("activesheet", []) => Ok(Some(Value::Object(
                self.worksheet_object(self.active_worksheet),
            ))),
            ("range" | "cells" | "rows" | "columns", _) => self.local_grid_member(name, arguments),
            (name, [])
                if self.event_scopes.is_empty()
                    && self
                        .form
                        .as_ref()
                        .is_some_and(|form| form.name.eq_ignore_ascii_case(name)) =>
            {
                Ok(Some(Value::Object(FORM_OBJECT)))
            }
            (name, []) => {
                if self.event_scopes.is_empty()
                    && self.form.is_some()
                    && let Some(value) = self.form_member(FORM_OBJECT, name, &[])?
                {
                    return Ok(Some(value));
                }
                if self
                    .ranges
                    .workbook_code_name
                    .as_ref()
                    .is_some_and(|code_name| code_name.eq_ignore_ascii_case(name))
                {
                    return Ok(Some(Value::Object(WORKBOOK_OBJECT)));
                }
                let sheet = self
                    .ranges
                    .worksheet_code_names
                    .iter()
                    .find(|(id, code_name)| {
                        code_name.eq_ignore_ascii_case(name) && self.sheet(**id).is_ok()
                    })
                    .map(|(&id, _)| id);
                Ok(sheet.map(|id| Value::Object(self.worksheet_object(id))))
            }
            _ => Ok(None),
        }
    }

    fn member_returns_variant(&self, class: &str, name: &str) -> bool {
        if class == "application" && name == "convertformula" {
            return true;
        }
        if class.eq_ignore_ascii_case("documentproperty")
            || class.eq_ignore_ascii_case("office.documentproperty")
        {
            return name == "value";
        }
        if class == "displayformat" {
            return matches!(name, "numberformat" | "horizontalalignment" | "verticalalignment" | "wraptext" | "indentlevel" | "orientation" | "shrinktofit" | "locked" | "formulahidden" | "mergecells");
        }
        if class.eq_ignore_ascii_case("excel.tab") {
            return matches!(name, "color" | "colorindex");
        }
        if class.eq_ignore_ascii_case("pagesetup") {
            return matches!(name, "zoom" | "fittopageswide" | "fittopagestall");
        }
        if class.eq_ignore_ascii_case("cellformat") {
            return matches!(
                name,
                "numberformat"
                    | "horizontalalignment"
                    | "verticalalignment"
                    | "wraptext"
                    | "shrinktofit"
                    | "locked"
                    | "formulahidden"
            );
        }
        let application = class.eq_ignore_ascii_case("application");
        if application && worksheet_functions::function(name).is_some()
            || name == "evaluate" && (application || class.eq_ignore_ascii_case("worksheet"))
            || name == "placement" && class.eq_ignore_ascii_case("chartobject")
        {
            return true;
        }
        if class.eq_ignore_ascii_case("worksheetfunction")
            && matches!(name, "lookup" | "hlookup" | "vlookup")
        {
            return true;
        }
        ((class.eq_ignore_ascii_case("listbox") || class.eq_ignore_ascii_case("combobox"))
            && matches!(name, "value" | "list"))
            || ((class.eq_ignore_ascii_case("font") || class.eq_ignore_ascii_case("interior"))
                && matches!(name, "themecolor" | "tintandshade"))
            || ((class.eq_ignore_ascii_case("border") || class.eq_ignore_ascii_case("borders"))
                && matches!(name, "color" | "linestyle" | "weight"))
            || (class.eq_ignore_ascii_case("font")
                && matches!(
                    name,
                    "name" | "size" | "bold" | "italic" | "strikethrough" | "underline" | "color" | "colorindex"
                ))
            || (class.eq_ignore_ascii_case("interior") && matches!(name, "color" | "colorindex"))
            || class.eq_ignore_ascii_case("range")
                && matches!(
                    name,
                    "value"
                        | "item"
                        | "value2"
                        | "formula"
                        | "formula2"
                        | "formular1c1"
                        | "formula2r1c1"
                        | "formulalocal"
                        | "formula2local"
                        | "formular1c1local"
                        | "formula2r1c1local"
                        | "numberformat"
                        | "numberformatlocal"
                        | "horizontalalignment"
                        | "verticalalignment"
                        | "wraptext"
                        | "mergecells"
                        | "shrinktofit"
                        | "indentlevel"
                        | "insertindent"
                        | "listnames"
                        | "createnames"
                        | "orientation"
                        | "text"
                        | "hasformula"
                        | "hasarray"
                        | "formulaarray"
                        | "hasspill"
                        | "locked"
                        | "formulahidden"
                        | "hidden"
                        | "outlinelevel"
                        | "showdetail"
                        | "rowheight"
                        | "columnwidth"
                        | "usestandardheight"
                        | "usestandardwidth"
                        | "countlarge"
                        | "top"
                        | "left"
                        | "width"
                        | "height"
                        | "filldown"
                        | "fillup"
                        | "fillleft"
                        | "fillright"
                        | "autofill"
                        | "clearoutline"
                        | "autooutline"
                )
    }

    fn member_result_vartype(&self, class: &str, name: &str) -> Option<i16> {
        match (class, name) {
            ("worksheetfunction", "creator") => Some(3),
            ("application", "international") => Some(12),
            ("file" | "folder", "datecreated" | "datelastmodified" | "datelastaccessed") => Some(7),
            ("stdfont", "size") => Some(6),
            ("stdfont", "name") => Some(8),
            ("stdfont", "charset" | "weight") => Some(2),
            ("stdfont", "bold" | "italic" | "underline" | "strikethrough") => Some(11),
            ("file" | "folder", "name" | "path") => Some(8),
            ("file" | "folder", "attributes") | ("files" | "folders", "count") => Some(3),
            ("file", "size") => Some(12),
            ("worksheetfunction", function) => worksheet_function_vartype(function),
            ("pivottables" | "pivotfields" | "pivotitems", "count")
            | ("pivotfield", "position" | "orientation" | "function")
            | ("pivotitem", "position")
            | ("pivotcache", "sourcetype") => Some(3),
            ("pivottable", "name") | ("pivotfield", "name" | "caption" | "sourcename")
            | ("pivotitem", "name" | "caption" | "sourcename" | "value") => Some(8),
            ("hyperlink", "address" | "subaddress" | "screentip" | "texttodisplay") => Some(8),
            ("pivottable", "refreshtable") | ("pivotfield", "showdetail")
            | ("pivotitem", "visible") => Some(11),
            ("pivotitem", "showdetail") => Some(12),
            ("range", "row" | "column" | "count") | ("worksheet", "index") => Some(3),
            ("workbook" | "worksheet", "name") | ("workbook", "path" | "fullname") => Some(8),
            _ => self.member_returns_variant(class, name).then_some(12),
        }
    }

    fn object_result_class(
        &self,
        receiver: Option<&str>,
        name: &str,
        indexed: bool,
    ) -> Option<&'static str> {
        match (receiver, name) {
            (Some("userform" | "image" | "commandbutton" | "label" | "checkbox" | "togglebutton" | "optionbutton"), "picture") if !indexed => Some("picture"),
            (Some("label" | "commandbutton" | "checkbox" | "optionbutton" | "togglebutton" | "userform" | "frame" | "textbox" | "listbox" | "combobox" | "tabstrip" | "multipage"), "font") if !indexed => Some("stdfont"),
            (Some("filesystemobject"), "getfile") => Some("file"),
            (Some("filesystemobject"), "getfolder")
            | (Some("file" | "folder"), "parentfolder")
            | (Some("folders"), "item") => Some("folder"),
            (Some("folder"), "files") => Some("files"),
            (Some("folder"), "subfolders") => Some("folders"),
            (Some("files"), "item") => Some("file"),
            (Some("file"), "openastextstream")
            | (Some("filesystemobject"), "opentextfile" | "createtextfile") => Some("textstream"),
            (None, "me") if !indexed => self.me.map(|object| {
                if object == WORKBOOK_OBJECT { "workbook" } else { "worksheet" }
            }),

            (None | Some("worksheet" | "application"), "range" | "cells" | "rows" | "columns")
            | (Some("worksheet"), "usedrange")
            | (
                Some("range"),
                "range" | "rows" | "columns" | "item" | "offset" | "resize" | "find" | "findnext"
                | "findprevious" | "specialcells" | "cells" | "entirerow" | "entirecolumn"
                | "mergearea" | "currentregion" | "end" | "spillparent" | "spillingtorange"
                | "next" | "previous"
                | "directprecedents" | "directdependents" | "precedents" | "dependents"
                | "rowdifferences" | "columndifferences",
            )
            | (Some("areas"), "item" | "parent")
            | (Some("name"), "referstorange")
            | (None | Some("application"), "intersect" | "union") => Some("range"),
            (None | Some("application"), "activecell") => Some("range"),
            (None | Some("application"), "selection") => Some("object"),
            (None | Some("application"), "previousselections") if indexed => Some("range"),
            (Some("range"), "areas") if indexed => Some("range"),
            (Some("range"), "areas") => Some("areas"),
            (Some("worksheet"), "shapes") => Some(if indexed { "shape" } else { "shapes" }),
            (Some("shapes"), "addshape" | "addtextbox" | "addline" | "addpicture" | "item") => Some("shape"),
            (Some("shapes"), "range") => Some("shaperange"),
            (Some("shaperange"), "item") => Some("shape"),
            (Some("shape"), "textframe") => Some("textframe"),
            (Some("shape"), "fill") => Some("fillformat"),
            (Some("shape"), "line") => Some("lineformat"),
            (Some("fillformat" | "lineformat"), "forecolor") => Some("colorformat"),
            (Some("fillformat" | "lineformat"), "parent") => Some("shape"),
            (Some("textframe"), "characters") => Some("characters"),
            (Some("shape"), "chart") => Some("chart"),
            (Some("shape" | "shapes"), "parent") => Some("worksheet"),
            (Some("worksheet"), "pivottables") => Some(if indexed { "pivottable" } else { "pivottables" }),
            (Some("range"), "pivottable") | (Some("pivottables"), "item") => Some("pivottable"),
            (Some("workbook"), "pivotcaches") => Some("pivotcaches"),
            (Some("pivotcaches"), "create" | "add" | "item") => Some("pivotcache"),
            (Some("pivottable"), "pivotcache") => Some("pivotcache"),
            (Some("pivotcache"), "createpivottable") => Some("pivottable"),
            (Some("pivottable"), "adddatafield") => Some("pivotfield"),
            (Some("pivottable"), "pivotfields" | "datafields") => Some(if indexed { "pivotfield" } else { "pivotfields" }),
            (Some("pivotfields"), "item") => Some("pivotfield"),
            (Some("pivotfield"), "pivotitems") => Some(if indexed { "pivotitem" } else { "pivotitems" }),
            (Some("pivotitems"), "item") => Some("pivotitem"),
            (Some("pivotitem" | "pivotitems"), "parent") => Some("pivotfield"),
            (Some("pivotfield" | "pivotfields"), "parent") => Some("pivottable"),
            (Some("pivottable"), "tablerange1" | "tablerange2" | "databodyrange" | "getpivotdata") => Some("range"),
            (Some("pivottable" | "pivottables"), "parent") => Some("worksheet"),
            (Some("pivottable" | "pivottables"), "application") => Some("application"),
            (Some("formatconditions"), "addcolorscale") => Some("colorscale"),
            (Some("formatconditions"), "adddatabar") => Some("databar"),
            (Some("formatconditions"), "addiconsetcondition") => Some("iconsetcondition"),
            (Some("workbook"), "iconsets") => Some(if indexed { "iconset" } else { "iconsets" }),
            (Some("iconsets"), "item") | (Some("iconsetcondition"), "iconset") => Some("iconset"),
            (Some("iconset"), "item") => Some("icon"),
            (Some("series"), "points") => Some(if indexed { "point" } else { "points" }),
            (Some("points"), "item") => Some("point"),
            (Some("point"), "format") => Some("chartformat"),
            (Some("chartformat"), "fill") => Some("fillformat"),
            (Some("iconsetcondition"), "iconcriteria") => Some(if indexed { "iconcriterion" } else { "iconcriteria" }),
            (Some("iconcriteria"), "item") => Some("iconcriterion"),
            (Some("databar"), "barcolor") => Some("formatcolor"),
            (Some("databar"), "minpoint" | "maxpoint") => Some("conditionvalue"),
            (Some("colorscale"), "colorscalecriteria") if indexed => Some("colorscalecriterion"),
            (Some("colorscale"), "colorscalecriteria") => Some("colorscalecriteria"),
            (Some("colorscalecriteria"), "item") => Some("colorscalecriterion"),
            (Some("colorscalecriterion"), "formatcolor") => Some("formatcolor"),
            (Some("range"), "font") => Some("font"),
            (Some("range"), "interior") => Some("interior"),
            (Some("application"), "findformat" | "replaceformat") => Some("cellformat"),
            (Some("cellformat"), "font") => Some("font"),
            (Some("cellformat"), "interior") => Some("interior"),
            (Some("cellformat"), "parent" | "application") => Some("application"),
            (Some("range"), "borders") => Some(if indexed { "border" } else { "borders" }),
            (Some("range"), "validation") => Some("validation"),
            (Some("range"), "currentarray") => Some("range"),
            (Some("range"), "comment" | "addcomment") => Some("comment"),
            (Some("range"), "commentthreaded") => Some("commentthreaded"),
            (Some("range" | "worksheet"), "hyperlinks") => {
                Some(if indexed { "hyperlink" } else { "hyperlinks" })
            }
            (Some("hyperlinks"), "item" | "add") => Some("hyperlink"),
            (Some("workbook"), "customdocumentproperties" | "builtindocumentproperties") => Some(if indexed {
                "documentproperty"
            } else {
                "documentproperties"
            }),
            (Some("documentproperties" | "office.documentproperties"), "item" | "add") => {
                Some("documentproperty")
            }
            (Some("documentproperty" | "office.documentproperty"), "parent") => Some("documentproperties"),
            (Some("documentproperty" | "office.documentproperty"), "application") => Some("application"),
            (Some("documentproperties" | "office.documentproperties"), "parent") => Some("workbook"),
            (Some("documentproperties" | "office.documentproperties"), "application") => {
                Some("application")
            }
            (Some("hyperlink"), "range") => Some("range"),
            (Some("hyperlink" | "hyperlinks"), "application") => Some("application"),
            (Some("worksheet"), "listobjects") => {
                Some(if indexed { "listobject" } else { "listobjects" })
            }
            (Some("range"), "listobject") | (Some("listobjects"), "item" | "add") => {
                Some("listobject")
            }
            (Some("listobject"), "listcolumns") => {
                Some(if indexed { "listcolumn" } else { "listcolumns" })
            }
            (Some("listobject"), "listrows") => Some(if indexed { "listrow" } else { "listrows" }),
            (Some("listcolumns"), "item" | "add") => Some("listcolumn"),
            (Some("listrows"), "item" | "add") => Some("listrow"),
            (Some("listcolumn" | "listrow"), "range") | (Some("listcolumn"), "databodyrange" | "total") => {
                Some("range")
            }
            (Some("listcolumn" | "listcolumns" | "listrow" | "listrows"), "parent") => {
                Some("listobject")
            }
            (Some("listcolumn" | "listcolumns" | "listrow" | "listrows"), "application") => {
                Some("application")
            }
            (
                Some("listobject"),
                "range" | "headerrowrange" | "databodyrange" | "totalsrowrange",
            ) => Some("range"),
            (Some("listobject" | "listobjects"), "parent") => Some("worksheet"),
            (Some("listobject" | "listobjects"), "application") => Some("application"),
            (Some("worksheet"), "comments") => Some(if indexed { "comment" } else { "comments" }),
            (Some("comments"), "item") => Some("comment"),
            (Some("comments"), "parent") => Some("worksheet"),
            (Some("comments"), "application") => Some("application"),
            (Some("comment"), "parent") => Some("range"),
            (Some("comment"), "application") => Some("application"),
            (Some("worksheet"), "commentsthreaded") | (Some("commentthreaded"), "replies") => {
                Some(if indexed { "commentthreaded" } else { "commentsthreaded" })
            }
            (Some("commentsthreaded"), "item") | (Some("author"), "parent") => {
                Some("commentthreaded")
            }
            (Some("commentthreaded"), "author") => Some("author"),
            (Some("commentthreaded" | "commentsthreaded" | "author"), "application") => {
                Some("application")
            }
            (Some("tabstrip"), "tabs") => Some(if indexed { "tab" } else { "tabs" }),
            (Some("tabstrip"), "selecteditem") | (Some("tabs"), "item" | "selecteditem") => {
                Some("tab")
            }
            (Some("tab" | "tabs"), "parent") => Some("tabstrip"),
            (Some("multipage"), "pages") => Some(if indexed { "page" } else { "pages" }),
            (Some("multipage"), "selecteditem") | (Some("pages"), "item" | "selecteditem") => {
                Some("page")
            }
            (Some("page" | "pages"), "parent") => Some("multipage"),
            (Some("page"), "controls") => Some(if indexed { "control" } else { "controls" }),
            (Some("tabstrip" | "tabs"), "add") => Some("tab"),
            (Some("multipage" | "pages"), "add") => Some("page"),
            (Some("borders"), "item") => Some("border"),
            (Some("font" | "interior" | "border" | "borders" | "validation"), "parent") => {
                Some("range")
            }
            (None | Some("application" | "workbook"), "worksheets") if indexed => Some("object"),
            (None | Some("application" | "workbook"), "worksheets") => Some("worksheets"),
            (None | Some("application" | "workbook" | "worksheet"), "names") => {
                Some(if indexed { "name" } else { "names" })
            }
            (Some("names"), "item" | "add") | (Some("range"), "name") => Some("name"),
            (Some("worksheet"), "chartobjects") => Some(if indexed {
                "chartobject"
            } else {
                "chartobjects"
            }),
            (Some("chartobjects"), "item" | "add") => Some("chartobject"),
            (Some("chartobject"), "chart") | (Some("charttitle" | "legend"), "parent") => {
                Some("chart")
            }
            (Some("chart"), "parent") => Some("chartobject"),
            (Some("chart"), "charttitle") => Some("charttitle"),
            (Some("chart"), "legend") => Some("legend"),
            (Some("chart"), "pivotlayout") => Some("pivotlayout"),
            (Some("pivotlayout"), "pivottable") => Some("pivottable"),
            (Some("pivotlayout"), "parent") => Some("chart"),
            (Some("pivotlayout"), "pivotfields") => Some(if indexed { "pivotfield" } else { "pivotfields" }),
            (Some("chart"), "chartgroups" | "areagroups" | "bargroups" | "columngroups" | "doughnutgroups" | "linegroups" | "piegroups" | "radargroups" | "xygroups") => {
                Some(if indexed { "chartgroup" } else { "chartgroups" })
            }
            (Some("chart"), "pie3dgroup" | "surfacegroup") => Some("chartgroup"),
            (Some("chartgroups"), "item") => Some("chartgroup"),
            (Some("chartgroup"), "seriescollection") => Some(if indexed { "series" } else { "seriescollection" }),
            (Some("chartgroup" | "chartgroups"), "parent") => Some("chart"),
            (Some("series"), "datalabels") => Some(if indexed { "datalabel" } else { "datalabels" }),
            (Some("datalabels"), "parent") => Some("series"),
            (Some("datalabels"), "item") | (Some("point"), "datalabel") => Some("datalabel"),
            (Some("datalabel"), "parent") => Some("point"),
            (Some("datalabels"), "application") => Some("application"),
            (Some("chartobject" | "chartobjects"), "parent") => Some("worksheet"),
            (None | Some("application" | "workbook"), "activesheet")
            | (Some("worksheets"), "item" | "add") => Some("object"),
            (None, "thisworkbook" | "activeworkbook")
            | (Some("application"), "activeworkbook")
            | (Some("worksheets" | "worksheet"), "parent") => Some("workbook"),
            (None | Some("application"), "workbooks") => Some(if indexed { "workbook" } else { "workbooks" }),
            (Some("workbooks"), "item") => Some("workbook"),
            (None | Some("application"), "activewindow") => Some("window"),
            (None | Some("application" | "workbook"), "windows") => Some(if indexed { "window" } else { "windows" }),
            (Some("windows"), "item") => Some("window"),
            (Some("window"), "activecell" | "selection" | "rangeselection") => Some("range"),
            (Some("window"), "activesheet") => Some("worksheet"),
            (Some("window"), "application") | (Some("windows"), "application") => Some("application"),
            (Some("window"), "parent") => Some("workbook"),
            (None | Some("application" | "workbook"), "sheets") => Some(if indexed { "object" } else { "sheets" }),
            (Some("sheets"), "item" | "add") => Some("object"),
            (Some("sheets"), "parent") => Some("workbook"),
            (Some("sheets"), "application") => Some("application"),
            (Some("workbooks"), "application" | "parent") | (Some("workbook"), "parent") => Some("application"),
            (Some("range"), "formatconditions") => Some(if indexed { "formatcondition" } else { "formatconditions" }),
            (Some("formatconditions"), "add" | "item") => Some("formatcondition"),
            (Some("formatconditions"), "addtop10") => Some("top10"),
            (Some("formatconditions"), "adduniquevalues") => Some("uniquevalues"),
            (Some("formatconditions"), "addaboveaverage") => Some("aboveaverage"),
            (Some("formatcondition" | "top10" | "uniquevalues" | "aboveaverage"), "font") => Some("font"),
            (Some("formatcondition" | "top10" | "uniquevalues" | "aboveaverage"), "interior") => Some("interior"),
            (Some("formatcondition" | "top10" | "uniquevalues" | "aboveaverage"), "appliesto") => Some("range"),
            (Some("range"), "displayformat") => Some("displayformat"),
            (Some("displayformat"), "font") => Some("font"),
            (Some("displayformat"), "interior") => Some("interior"),
            (Some("displayformat"), "borders") => Some(if indexed { "border" } else { "borders" }),
            (Some("displayformat"), "parent") => Some("range"),
            (Some("range"), "parent") => Some("object"),
            (Some("range"), "worksheet") | (Some("pagesetup" | "outline"), "parent") => {
                Some("worksheet")
            }
            (Some("worksheet"), "pagesetup") => Some("pagesetup"),
            (Some("worksheet"), "outline") => Some("outline"),
            (Some("worksheet"), "protection") => Some("protection"),
            (Some("protection"), "alloweditranges") => Some(if indexed { "alloweditrange" } else { "alloweditranges" }),
            (Some("alloweditranges"), "item" | "add") => Some("alloweditrange"),
            (Some("alloweditrange"), "range") => Some("range"),
            (Some("worksheet"), "tab") => Some("excel.tab"),
            (Some("excel.tab"), "parent") => Some("worksheet"),
            (Some("excel.tab"), "application") => Some("application"),
            (Some("worksheet"), "next" | "previous") => Some("worksheet"),
            (Some("worksheet" | "listobject"), "autofilter") => Some("autofilter"),
            (Some("worksheet" | "listobject"), "sort") => Some("sort"),
            (Some("sort"), "sortfields") => Some(if indexed { "sortfield" } else { "sortfields" }),
            (Some("sortfields"), "add" | "add2" | "item") => Some("sortfield"),
            (Some("sort"), "rng") | (Some("sortfield"), "key") => Some("range"),
            (Some("sortfield"), "sortonvalue") => Some("sortonvalue"),
            (Some("autofilter"), "range") => Some("range"),
            (Some("autofilter"), "filters") => Some(if indexed { "filter" } else { "filters" }),
            (Some("filters"), "item") => Some("filter"),
            (Some("pagesetup"), member) if page_setup::picture_position(member).is_some() => Some("graphic"),
            (Some("graphic"), "parent") => Some("pagesetup"),
            (Some("graphic"), "application") => Some("application"),
            (Some("pagesetup"), "firstpage" | "evenpage") => Some("excel.page"),
            (
                Some("excel.page" | "page"),
                "leftheader" | "centerheader" | "rightheader" | "leftfooter" | "centerfooter"
                | "rightfooter",
            ) => Some("headerfooter"),
            (None | Some("application"), "worksheetfunction") => Some("worksheetfunction"),
            (Some("worksheetfunction"), "application" | "parent") => Some("application"),
            (None | Some("application"), "addins") => Some(if indexed { "addin" } else { "addins" }),
            (Some("addins"), "item" | "add") => Some("addin"),
            (
                None
                | Some("workbook" | "worksheet" | "worksheets" | "range" | "areas" | "pagesetup"),
                "application",
            ) => Some("application"),
            (None, name) if !indexed => self.document_class(name),
            _ => None,
        }
    }

    fn object_setter_receiver_class(
        &self,
        name: &str,
        value: ObjectHandle,
    ) -> Option<&'static str> {
        match name {
            "values" | "xvalues" if self.range(value).is_ok_and(|range| range.view != RangeView::Areas) => {
                Some("Series")
            }
            "iconset" if matches!(ConditionObject::decode(value), Some(ConditionObject::IconSet(_))) => {
                Some("IconSetCondition")
            }
            _ => None,
        }
    }

    fn member_parameters(&self, object: ObjectHandle, name: &str) -> &'static [&'static str] {
        if let Some(caller) = self.caller.as_ref()
            && let Some(target) = caller.target(object)
        {
            return caller.host.member_parameters(target, name);
        }
        if let Ok(Some(target)) = self.ranges.program_forms.target(object) {
            return self.member_parameters(target.local, name);
        }
        if let Some(parameters) = file_dialog::FileDialogs::parameters(object, name) {
            return parameters;
        }
        if name == "move" && self.form_control_index(object).is_some() {
            return &["left", "top", "width", "height", "layout"];
        }
        if object == APPLICATION_OBJECT && name == "international" {
            return &["index"];
        }
        if object == APPLICATION_OBJECT && name == "convertformula" {
            return convert_formula::PARAMETERS;
        }
        let object_type = self.object_type(object);
        if object_type == Some("Outline") && name == "showlevels" {
            return &["rowlevels", "columnlevels"];
        }
        if object_type == Some("FileSystemObject") {
            return file_system_object::parameters(name);
        }
        if object_type == Some("File") && name == "openastextstream" {
            return &["iomode", "format"];
        }
        if matches!(object_type, Some("Files" | "Folders")) && name == "item" {
            return &["key"];
        }
        if object_type == Some("TextStream") {
            return match name {
                "read" | "skip" => &["characters"],
                "write" | "writeline" => &["string"],
                "writeblanklines" => &["lines"],
                _ => &[],
            };
        }
        if matches!(object_type, Some("WorksheetFunction" | "Application"))
            && let Some(function) = worksheet_functions::function(name)
        {
            return worksheet_functions::function_parameters(function);
        }
        if object == addins::COLLECTION {
            return match name {
                "add" => &["filename", "copyfile"],
                "item" => &["index"],
                _ => &[],
            };
        }
        if object == APPLICATION_OBJECT && name == "addins" {
            return &["index"];
        }
        match (name, object_type) {
            ("runautomacros", Some("Workbook")) => &["which"],
            ("printout", Some("Workbook" | "Worksheet")) => print_out::PARAMETERS,
            ("printpreview", Some("Workbook" | "Worksheet")) => &["enablechanges"],
            #[cfg(not(target_family = "wasm"))]
            ("exportasfixedformat", Some("Workbook" | "Worksheet" | "Range")) => fixed_format::PARAMETERS,
            ("applydatalabels", Some("Series" | "Chart")) => charts::labels::APPLY_PARAMETERS,
            ("datalabels", Some("Series")) | ("item", Some("DataLabels")) => &["index"],
            ("saveas", Some("Workbook")) => &["filename", "fileformat"],
            ("savecopyas", Some("Workbook")) => &["filename"],
            ("linksources", Some("Workbook")) => &["type"],
            ("updatelink", Some("Workbook")) => &["name", "type"],
            ("breaklink", Some("Workbook")) => &["name", "type"],
            ("changelink", Some("Workbook")) => &["name", "newname", "type"],
            ("inputbox", Some("Application")) => application_input::PARAMETERS,
            ("getopenfilename", Some("Application")) => file_dialog::GET_OPEN_PARAMETERS,
            ("onkey", Some("Application")) => on_key::PARAMETERS,
            ("characters", Some("Range")) => cell_characters::PARAMETERS,
            ("getsaveasfilename", Some("Application")) => file_dialog::GET_SAVE_AS_PARAMETERS,
            ("filedialog", Some("Application")) => file_dialog::FILE_DIALOG_PARAMETERS,
            ("add", Some("Controls")) => &["progid", "name", "visible"],
            ("move", Some("Controls")) => &["x", "y"],
            ("scroll", Some("UserForm" | "Frame" | "Page")) => &["actionx", "actiony"],
            ("item", Some("Controls" | "Tabs" | "Pages"))
            | ("controls", Some("UserForm" | "Frame" | "Page"))
            | ("tabs", Some("TabStrip"))
            | ("pages", Some("MultiPage")) => &["collectionindex"],
            ("range", Some("Worksheet" | "Application" | "Range"))
            | ("rows" | "columns", Some("Worksheet" | "Application" | "Range"))
            | ("cells", Some("Worksheet" | "Application"))
            | ("evaluate", Some("Worksheet" | "Application" | "Chart"))
            | ("intersect" | "union" | "goto" | "previousselections" | "caller" | "volatile", Some("Application"))
            | ("inchestopoints" | "centimeterstopoints", Some("Application"))
            | ("worksheets", Some("Workbook" | "Application"))
            | ("names", Some("Workbook" | "Worksheet" | "Application")) => {
                self.global_parameters(name)
            }
            ("printquality", Some("PageSetup")) => &["index"],
            ("alloweditranges", Some("Protection")) | ("item", Some("AllowEditRanges")) => &["index"],
            ("customdocumentproperties" | "builtindocumentproperties", Some("Workbook"))
            | ("item", Some("DocumentProperties")) => &["index"],
            ("add", Some("DocumentProperties")) => document_properties::ADD_PARAMETERS,
            ("addcolorscale", Some("FormatConditions")) => &["colorscaletype"],
            ("modify", Some("ConditionValue")) => &["newtype", "newvalue"],
            ("item", Some("ColorScaleCriteria")) | ("colorscalecriteria", Some("ColorScale")) => &["index"],
            ("item", Some("IconSets" | "IconSet" | "IconCriteria")) | ("iconsets", Some("Workbook")) | ("iconcriteria", Some("IconSetCondition")) => &["index"],
            ("points", Some("Series")) | ("item", Some("Points")) => &["index"],
            ("add", Some("FormatConditions")) | ("modify", Some("FormatCondition")) => format_conditions::PARAMETERS,
            ("create", Some("PivotCaches")) => &["sourcetype", "sourcedata", "version"],
            ("item", Some("PivotCaches")) => &["index"],
            ("add", Some("PivotCaches")) => &["sourcetype", "sourcedata"],
            ("createpivottable", Some("PivotCache")) => &["tabledestination", "tablename", "readdata", "defaultversion"],
            ("adddatafield", Some("PivotTable")) => &["field", "caption", "function"],
            ("getpivotdata", Some("PivotTable")) => pivot_tables::GET_DATA_PARAMETERS,
            ("addtextbox", Some("Shapes")) => &["orientation", "left", "top", "width", "height"],
            ("addline", Some("Shapes")) => &["beginx", "beginy", "endx", "endy"],
            ("addpicture", Some("Shapes")) => &["filename", "linktofile", "savewithdocument", "left", "top", "width", "height"],
            ("zorder", Some("Shape")) => &["zordercmd"],
            ("characters", Some("TextFrame")) => &["start", "length"],
            ("addshape", Some("Shapes")) => &["type", "left", "top", "width", "height"],
            ("flip", Some("Shape")) => &["flipcmd"],
            ("shapes", Some("Worksheet")) | ("item", Some("Shapes" | "ShapeRange"))
            | ("range", Some("Shapes")) => &["index"],
            ("pivottables", Some("Worksheet")) | ("item", Some("PivotTables" | "PivotFields"))
            | ("pivotfields" | "datafields", Some("PivotTable"))
            | ("pivotfields", Some("PivotLayout")) => &["index"],
            ("pivotitems", Some("PivotField")) | ("item", Some("PivotItems")) => &["index"],
            ("item", Some("FormatConditions")) | ("formatconditions", Some("Range")) => &["index"],
            ("modifyappliestorange", Some("FormatCondition" | "Top10" | "UniqueValues" | "AboveAverage" | "ColorScale" | "Databar")) => &["range"],
            ("ontime", Some("Application")) => &["earliesttime", "procedure", "latesttime", "schedule"],
            ("workbooks", Some("Application")) | ("item", Some("Workbooks")) => &["index"],
            ("add", Some("Workbooks")) => &["template"],
            ("open", Some("Workbooks")) => open_workbooks::OPEN_PARAMETERS,
            ("opentext", Some("Workbooks")) => open_workbooks::OPEN_TEXT_PARAMETERS,
            ("close", Some("Workbook")) if self.ranges.opened_workbooks.class(object).is_some() => {
                open_workbooks::CLOSE_PARAMETERS
            }
            ("wait", Some("Application")) => &["time"],
            ("windows", Some("Application" | "Workbook")) | ("item", Some("Windows")) => &["index"],
            ("sheets", Some("Application" | "Workbook")) | ("item", Some("Sheets")) => &["index"],
            ("add", Some("AllowEditRanges")) => &["title", "range", "password"],
            ("changepassword", Some("AllowEditRange")) => &["password"],
            ("item", Some("Worksheets" | "Areas" | "Names"))
            | ("item", Some("ChartObjects" | "SeriesCollection" | "ChartGroups"))
            | ("chartobjects", Some("Worksheet"))
            | ("seriescollection" | "chartgroups" | "areagroups" | "bargroups" | "columngroups" | "doughnutgroups" | "linegroups" | "piegroups" | "radargroups" | "xygroups", Some("Chart"))
            | ("seriescollection", Some("ChartGroup"))
            | ("areas", Some("Range")) => &["index"],
            ("add", Some("Sheets" | "Worksheets")) => &["before", "after", "count", "type"],
            ("add", Some("ChartObjects")) => &["left", "top", "width", "height"],
            ("setsourcedata", Some("Chart")) => &["source", "plotby"],
            ("axes", Some("Chart")) | ("item", Some("Axes")) => &["type", "axisgroup"],
            ("hasaxis", Some("Chart")) => &["index1", "index2"],
            ("move" | "copy", Some("Worksheet")) => &["before", "after"],
            ("paste", Some("Worksheet")) => &["destination", "link"],
            ("add", Some("Names")) => &[
                "name",
                "refersto",
                "visible",
                "macrotype",
                "shortcutkey",
                "category",
                "namelocal",
                "referstolocal",
                "categorylocal",
                "referstor1c1",
                "referstor1c1local",
            ],
            ("item", Some("Borders")) | ("borders", Some("Range")) => &["index"],
            ("borderaround", Some("Range")) => borders::AROUND_PARAMETERS,
            ("goalseek", Some("Range")) => range_goal_seek::PARAMETERS,
            ("texttocolumns", Some("Range")) => range_text_columns::PARAMETERS,
            ("colors", Some("Workbook")) => &["index"],
            ("protect", Some("Worksheet")) => protection::WORKSHEET_PARAMETERS,
            ("protect", Some("Workbook")) => protection::WORKBOOK_PARAMETERS,
            ("unprotect", Some("Workbook" | "Worksheet")) => &["password"],
            ("add" | "modify", Some("Validation")) => {
                &["type", "alertstyle", "operator", "formula1", "formula2"]
            }
            ("item" | "cells", Some("Range")) => &["rowindex", "columnindex"],
            ("merge", Some("Range")) => &["across"],
            ("cut", Some("Range")) => &["destination"],
            ("copy", Some("Range")) => &["destination"],
            #[cfg(windows)]
            ("copyfromrecordset", Some("Range")) => recordset::PARAMETERS,
            ("pastespecial", Some("Range")) => &["paste", "operation", "skipblanks", "transpose"],
            ("autofill", Some("Range")) => &["destination", "type"],
            ("consolidate", Some("Range")) => range_consolidate::PARAMETERS,
            ("subtotal", Some("Range")) => range_subtotal::PARAMETERS,
            ("autofilter", Some("Range")) => auto_filter::PARAMETERS,
            ("advancedfilter", Some("Range")) => auto_filter::ADVANCED_PARAMETERS,
            ("removeduplicates", Some("Range")) => range_remove_duplicates::PARAMETERS,
            ("delete", Some("Range")) => &["shift"],
            ("insert", Some("Range")) => &["shift", "copyorigin"],
            ("notetext", Some("Range")) => range_notes::PARAMETERS,
            ("addcomment", Some("Range")) => &["text"],
            ("text", Some("Comment")) => range_notes::COMMENT_TEXT_PARAMETERS,
            ("comments", Some("Worksheet")) | ("item", Some("Comments")) => &["index"],
            ("commentsthreaded", Some("Worksheet")) | ("item", Some("CommentsThreaded"))
            | ("replies", Some("CommentThreaded")) => &["index"],
            ("text", Some("CommentThreaded")) => range_notes::COMMENT_TEXT_PARAMETERS,
            ("hyperlinks", Some("Worksheet" | "Range")) | ("item", Some("Hyperlinks")) => {
                &["index"]
            }
            ("add", Some("Hyperlinks")) => range_hyperlinks::ADD_PARAMETERS,
            ("listobjects", Some("Worksheet")) | ("item", Some("ListObjects")) => &["index"],
            ("add", Some("ListObjects")) => list_objects::ADD_PARAMETERS,
            ("resize", Some("ListObject")) => &["range"],
            ("add", Some("ListRows")) => &["position", "alwaysinsert"],
            ("add", Some("ListColumns")) => &["position"],
            ("listcolumns" | "listrows", Some("ListObject"))
            | ("item", Some("ListColumns" | "ListRows")) => &["index"],
            ("filters", Some("AutoFilter")) | ("item", Some("Filters")) => &["index"],
            ("replace", Some("Range")) => range_replace::PARAMETERS,
            ("address" | "addresslocal", Some("Range")) => &[
                "rowabsolute",
                "columnabsolute",
                "referencestyle",
                "external",
                "relativeto",
            ],
            ("table", Some("Range")) => &["rowinput", "columninput"],
            ("offset", Some("Range")) => &["rowoffset", "columnoffset"],
            ("end", Some("Range")) => &["direction"],
            ("sort", Some("Range")) => range_sort::PARAMETERS,
            ("setrange", Some("Sort")) => &["rng"],
            ("add", Some("SortFields")) => &sort_objects::ADD_PARAMETERS[..5],
            ("add2", Some("SortFields")) => sort_objects::ADD_PARAMETERS,
            ("sortfields", Some("Sort")) | ("item", Some("SortFields")) => &["index"],
            ("seticon", Some("SortField")) => &["icon"],
            ("resize", Some("Range")) => &["rowsize", "columnsize"],
            ("find", Some("Range")) => FIND_PARAMETERS,
            ("findnext" | "findprevious", Some("Range")) => &["after"],
            ("specialcells", Some("Range")) => &["type", "value"],
            ("insertindent", Some("Range")) => &["insertamount"],
            ("createnames", Some("Range")) => &["top", "left", "bottom", "right"],
            ("rowdifferences" | "columndifferences", Some("Range")) => &["comparison"],
            ("value", Some("Range")) => &["rangevaluedatatype"],
            ("additem", Some("ListBox" | "ComboBox")) => &["item", "varindex"],
            ("list", Some("ListBox" | "ComboBox")) => &["row", "column"],
            ("column", Some("ListBox" | "ComboBox")) => &["column", "row"],
            ("removeitem", Some("ListBox" | "ComboBox")) | ("selected", Some("ListBox")) => {
                &["index"]
            }
            ("add", Some("TabStrip" | "Tabs" | "MultiPage" | "Pages")) => {
                &["name", "caption", "index"]
            }
            ("remove", Some("Controls" | "TabStrip" | "Tabs" | "MultiPage" | "Pages")) => &["collectionindex"],
            ("add", Some("Dictionary")) => &["key", "item"],
            ("exists" | "remove" | "item" | "key", Some("Dictionary")) => &["key"],
            _ => &[],
        }
    }

    fn member_parameter_alias(
        &self,
        object: ObjectHandle,
        member: &str,
        argument: &str,
    ) -> Option<&'static str> {
        if argument.eq_ignore_ascii_case("index")
            && matches!(
                (member, self.object_type(object)),
                ("item", Some("Tabs" | "Pages"))
                    | ("tabs", Some("TabStrip"))
                    | ("pages", Some("MultiPage"))
            )
        {
            Some("collectionindex")
        } else {
            None
        }
    }

    #[cfg(windows)]
    fn member_parameter_names(
        &self,
        object: ObjectHandle,
        name: &str,
    ) -> Result<Option<Vec<String>>, HostError> {
        let known = self.member_parameters(object, name);
        let resolved = self.ranges.automation.parameter_names(object, name)?;
        Ok(resolved.filter(|names| {
            known.is_empty()
                || names.len() == known.len()
                    && names
                        .iter()
                        .zip(known)
                        .all(|(name, expected)| name.eq_ignore_ascii_case(expected))
        }))
    }

    #[cfg(windows)]
    fn writable_parameters(&self, object: ObjectHandle, name: &str, count: usize) -> Result<Vec<(usize, i16, bool)>, HostError> {
        self.ranges.automation.writable_parameters(object,name,count)
    }

    #[cfg(windows)]
    fn array_reference_parameters(
        &self,
        object: ObjectHandle,
        name: &str,
        argument_count: usize,
    ) -> Result<Vec<(usize, i16)>, HostError> {
        self.ranges
            .automation
            .array_reference_parameters(object, name, argument_count)
    }

    #[cfg(windows)]
    fn member_with_array_references(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
        references: &[Option<usize>],
        arrays: &[&Value],
    ) -> Result<(Value, Vec<Value>), HostError> {
        self.ranges
            .automation
            .member_with_array_references(object, name, arguments, references, arrays)
    }

    fn member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if self.calculating_project.is_some() && !matches!(name, "volatile" | "caller" | "range" | "cells" | "rows" | "columns" | "value" | "value2" | "text" | "row" | "column" | "count" | "countlarge" | "item" | "address" | "name" | "worksheets" | "activesheet" | "worksheetfunction") {
            return Err(HostError::new(1004, "Unsupported operation in a worksheet function"));
        }
        if file_dialog::FileDialogs::object_type(object).is_some() {
            return self.file_dialog_member(object, name, arguments);
        }
        if self.ranges.characters.object_type(object).is_some() {
            return self.characters_member(object, name, arguments);
        }
        if let Some(owner) = self.form_font_owner(object) {
            return match owner.font(self.form.as_ref().expect("font parent form")) {
                Some(font) => font.member(name, arguments),
                None => form_fonts::FormFont::default().member(name, arguments),
            };
        }
        if let Some(class) = self.ranges.opened_workbooks.class(object) {
            if matches!(class, "Sheets" | "Worksheets") && name == "add" {
                return self.add_to_open_workbook(object, arguments);
            }
            if class == "Range" && matches!(name, "find" | "findnext" | "findprevious") {
                return self.find_in_range(object, name, arguments);
            }
            if class == "Range" && matches!(name, "sort" | "removeduplicates" | "delete" | "insert") {
                let (_, worksheet, _, areas) = self.ranges.opened_workbooks.paste_target(object)?;
                let range = RangeObject { worksheet, areas, view: RangeView::Cells, areas_parent: None };
                if name == "delete" {
                    return self.delete_range_cells(&range, Some(object), arguments);
                }
                if name == "insert" {
                    return self.insert_range_cells(&range, Some(object), arguments);
                }
                if name == "removeduplicates" {
                    return self.remove_range_duplicates(&range, Some(object), arguments);
                }
                return self.sort_range(&range, Some(object), arguments);
            }
            if class == "Range" && name == "replace" {
                return self.replace_in_range(object, arguments);
            }
            if class == "Range" && name == "specialcells" {
                return self.special_cells(object, arguments);
            }
            if class == "Range" && matches!(name, "rowdifferences" | "columndifferences") {
                return self.range_differences(object, arguments, name == "rowdifferences");
            }
            if class == "Range" && let Some(direction) = range_fill_direction(name, arguments)? {
                return self.fill_added_range(object, direction);
            }
            if class == "Range" && name == "pastespecial" {
                return self.paste_special_into_added(object, arguments);
            }
            if class == "Range" && matches!(name, "merge" | "unmerge") {
                let across = match (name, arguments) {
                    ("merge", [] | [_]) => Some(address_flag(arguments.first(), false)?),
                    ("unmerge", []) => None,
                    _ => return Err(HostError::new(450, "Invalid merge arguments")),
                };
                self.merge_added_range(object, across)?;
                return Ok(Some(Value::Empty));
            }
            if class == "Range" && matches!(name, "autofit" | "insertindent" | "borderaround") {
                self.format_added_range(object, name, arguments)?;
                return Ok(Some(Value::Empty));
            }
            if class == "Range" && matches!(name, "clearcontents" | "clearformats" | "clear") {
                if !arguments.is_empty() { return Err(HostError::new(450, "Range clearing takes no arguments")); }
                self.clear_added_range(object, name)?;
                return Ok(Some(Value::Empty));
            }
            if class == "Workbook" && name == "close" {
                return self.close_open_workbook(object, arguments);
            }
            if class == "Workbook" && matches!(name, "saveas" | "savecopyas") {
                return self.save_added_workbook(object, arguments, name == "savecopyas");
            }
            if class == "Range" && name == "copy" {
                return self.copy_open_workbook_range(object, arguments);
            }
            if class == "Range" && matches!(
                name, "width" | "height" | "top" | "left" | "rowheight" | "columnwidth"
                    | "usestandardheight" | "usestandardwidth"
            ) {
                let (value, work) = self.ranges.opened_workbooks.range_dimension(
                    object, name, arguments, self.geometry_work,
                )?;
                self.geometry_work = work;
                return Ok(value);
            }
            let settings = open_workbooks::ReadSettings {
                formula: (formula_local::canonical_member(name).is_some()
                    || matches!(name, "referstolocal" | "referstor1c1local" | "addresslocal"))
                    .then(|| formula_local::Separators::for_host(self)),
                numeric: if name == "text" { self.ranges.number_separators.display(self) } else { None },
                number_format: (name == "numberformatlocal").then(|| number_format_local::Notation::regional(self)),
            };
            return self.ranges.opened_workbooks.member(object, name, arguments, settings);
        }
        if addins::is_caller_object(object) {
            return self.caller.as_mut().ok_or_else(addins::caller_closed)?
                .member(object, name, arguments);
        }
        if object == addins::COLLECTION || addins::index(object).is_some() {
            return self.addin_member(object, name, arguments);
        }
        if let Some(target) = self.ranges.program_forms.target(object)? {
            return self.with_program_form(target.instance, |host| host.member(target.local, name, arguments))
                .and_then(|value| self.ranges.program_forms.wrap(target.instance, value));
        }
        if let Some(pivot) = self.ranges.pivots.get(object).cloned() {
            return self.pivot_member(pivot, name, arguments);
        }
        if let Some(shape) = self.ranges.shapes.get(object) {
            return self.shape_member(shape, name, arguments);
        }
        if let Some(picture) = self.ranges.pictures.get(&object.0) {
            if !arguments.is_empty() {
                return Err(HostError::new(450, "Picture properties take no arguments"));
            }
            return Ok(match name {
                "type" => Some(Value::Integer(picture.metrics.kind)),
                "width" => Some(Value::Long(picture.metrics.width)),
                "height" => Some(Value::Long(picture.metrics.height)),
                _ => None,
            });
        }
        if let Some((worksheet, position)) = self.header_footer_picture_object(object) {
            return self.header_footer_picture_member(worksheet, position, name, arguments);
        }
        if object == document_properties::BUILTINS {
            return self.builtin_properties_member(name, arguments);
        }
        if let Some(index) = document_properties::builtin_index(object) {
            return self.builtin_property_member(index, name, arguments);
        }
        if object == document_properties::COLLECTION {
            return self.custom_properties_member(name, arguments);
        }
        if let Some(index) = document_properties::property_index(object) {
            return self.document_property_member(index, name, arguments);
        }
        if let Some((owner, kind)) = self.filter_object(object) {
            return self.filter_member(owner, kind, name, arguments);
        }
        if let Some(sort) = self.ranges.sorts.find(object) {
            return self.sort_member(sort, name, arguments);
        }
        if let Some(key) = self.ranges.notes.key(object) {
            return self.comment_member(object, key, name, arguments);
        }
        if let Some(sheet) = self.comments_worksheet(object) {
            return self.comments_member(sheet, name, arguments);
        }
        if let Some(thread) = self.ranges.threads.get(object).cloned() {
            return self.threaded_comment_member(thread, name, arguments);
        }
        if let Some(scope) = self.hyperlinks_scope(object) {
            return self.hyperlinks_member(scope, name, arguments);
        }
        if let Some(range) = self.hyperlink_range(object) {
            return self.hyperlink_member(range, name, arguments);
        }
        if let Some(sheet) = self.list_objects_sheet(object) {
            return self.list_objects_member(sheet, name, arguments);
        }
        if self.ranges.tables.key(object).is_some() {
            return self.list_object_member(object, name, arguments);
        }
        if let Some(part) = self.ranges.tables.parts.part(object) {
            return self.list_part_member(part, name, arguments);
        }
        if find_format::object_type(object).is_some() {
            return self.cell_format_member(object, name, arguments);
        }
        if program_forms::is_return_boolean(object) && name == "value" && arguments.is_empty() {
            return self.ranges.program_forms.return_boolean(object).map(|value| Some(Value::Boolean(*value)));
        }
        if form_viewport::is_return_single(object) && name == "value" && arguments.is_empty() {
            return self.return_single(object).map(|value| Some(Value::Single(*value)));
        }
        if is_return_integer(object) && name == "value" && arguments.is_empty() {
            return self
                .form
                .as_ref()
                .and_then(|form| form.return_integer)
                .filter(|(handle, _)| *handle == object)
                .map(|(_, value)| value)
                .or_else(|| self.ranges.program_forms.key_argument(object).copied())
                .map(|value| Some(Value::Integer(value)))
                .ok_or_else(|| {
                    HostError::new(91, "The form event argument is no longer available")
                });
        }
        #[cfg(windows)]
        if self.ranges.automation.contains(object) {
            return self.ranges.automation.member(object, name, arguments);
        }
        if object == FORM_OBJECT
            || self.form_control_index(object).is_some()
            || self.control_collection_parent(object).is_some()
        {
            return self.form_member(object, name, arguments);
        }
        if tab_strip::object_type(object).is_some() {
            if let Some(strip) = tab_strip::collection(object)
                && matches!(name, "add" | "remove" | "clear")
            {
                return self.edit_tabs(strip, name, arguments).map(Some);
            }
            return self.tab_member(object, name, arguments);
        }
        if self.ranges.file_system_objects.contains(object) {
            if name == "getfile" {
                return self.ranges.file_system_objects.file(self.book_path.as_deref(), arguments);
            }
            if name == "getfolder" {
                return self.ranges.file_system_objects.folder(self.book_path.as_deref(), arguments);
            }
            if matches!(name, "opentextfile" | "createtextfile") {
                #[cfg(not(target_family = "wasm"))]
                {
                    let code_page = self.ansi_code_page();
                    return self.ranges.file_system_objects.open_text_file(
                        self.book_path.as_deref(), name, arguments, code_page, self.debugger.is_none(),
                    );
                }
                #[cfg(target_family = "wasm")]
                return Err(HostError::new(70, "The file system is unavailable"));
            }
            return file_system_object::member(self.book_path.as_deref(), name, arguments);
        }
        if let Some(index) = self.ranges.file_system_objects.stream_index(object) {
            return self.ranges.file_system_objects.stream_member(index, name, arguments);
        }
        if let Some(index) = self.ranges.file_system_objects.file_index(object) {
            let code_page = self.ansi_code_page();
            return self.ranges.file_system_objects.file_member(
                index, self.book_path.as_deref(), name, arguments, code_page, self.debugger.is_none(),
            );
        }
        if self.ranges.file_system_objects.folder_object_type(object).is_some() {
            return self.ranges.file_system_objects.folder_member(object, self.book_path.as_deref(), name, arguments);
        }
        if object == WORKSHEET_FUNCTION_OBJECT {
            return match (name, arguments) {
                ("application" | "parent", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
                ("creator", []) => Ok(Some(Value::Long(XL_CREATOR_CODE))),
                ("application" | "parent" | "creator", _) =>
                    Err(HostError::new(450, "WorksheetFunction properties take no arguments")),
                _ => match worksheet_functions::function(name) {
                    Some(function) => self.call_worksheet_function(function, arguments, true),
                    None => Ok(None),
                },
            };
        }
        if object == APPLICATION_OBJECT {
            if let Some(caller) = &mut self.caller {
                if matches!(name, "enableevents" | "displayalerts" | "international" | "calculationstate" | "statusbar")
                    || international::is_separator_setting(name)
                {
                    return caller.host.member(object, name, arguments);
                }
                if arguments.iter().any(|argument| {
                    matches!(argument, Value::Object(value) if addins::is_caller_object(*value))
                }) && matches!(name, "intersect" | "union" | "goto") {
                    return caller.global(name, arguments);
                }
            }
            if let Some(function) = worksheet_functions::function(name) {
                return self.call_worksheet_function(function, arguments, false);
            }
            if name == "run" {
                if let Some((book, procedure)) = arguments.first().and_then(|value| {
                    if let Value::Text(specification) = value { addins::split_macro(specification) } else { None }
                }) {
                    return self.invoke_addin(&book, procedure, &arguments[1..]);
                }
                return Err(HostError::new(1004, "The named VBA macro could not be resolved"));
            }
            if name == "addins" {
                return self.addin_collection(arguments);
            }
            if international::is_separator_setting(name) {
                return self.ranges.number_separators.property(self, name, arguments);
            }
            return match (name, arguments) {
                ("pathseparator", []) => Ok(Some(Value::Text(std::path::MAIN_SEPARATOR_STR.into()))),
                ("pathseparator", _) => Err(HostError::new(450, "PathSeparator takes no arguments")),
                ("findformat", []) => Ok(Some(Value::Object(find_format::OBJECT))),
                ("replaceformat", []) => Ok(Some(Value::Object(find_format::REPLACE_OBJECT))),
                ("findformat" | "replaceformat", _) => Err(HostError::new(
                    450,
                    "CellFormat properties take no arguments",
                )),
                ("worksheetfunction", []) => self.global(name, arguments),
                ("convertformula", arguments) => self.convert_formula(arguments).map(Some),
                ("evaluate", arguments) if self.ranges.opened_workbooks.active.is_none() => {
                    self.evaluate(self.active_worksheet, arguments)
                }
                ("evaluate", arguments) => self.external_active_range(
                    self.ranges.opened_workbooks.active.expect("external window"), name, arguments,
                ),
                ("inchestopoints" | "centimeterstopoints" | "thisworkbook", _) => self.global(name, arguments),
                ("intersect", _) => self.intersect(arguments),
                ("union", _) => self.union(arguments),
                ("goto", _) => self.global(name, arguments),
                ("ontime", _) => self.schedule_macro(arguments),
                ("onkey", _) => self.application_on_key(arguments),
                ("inputbox", _) => self.application_input_box(arguments),
                ("getopenfilename", _) => self.get_open_filename(arguments),
                ("getsaveasfilename", _) => self.get_save_as_filename(arguments),
                ("filedialog", _) => self.application_file_dialog(arguments),
                ("volatile", _) => self.application_volatile(arguments),
                ("caller", _) => self.application_caller(arguments),
                ("previousselections", _) => self.previous_selections(arguments),
                ("range" | "cells" | "rows" | "columns", _) => {
                    if let Some(book) = self.ranges.opened_workbooks.active {
                        self.external_active_range(book, name, arguments)
                    } else if self.ranges.isolated_addin {
                        self.global(name, arguments)
                    } else {
                        self.worksheet_member(self.active_worksheet, name, arguments)
                    }
                }
                (
                    "worksheets"
                    | "sheets"
                    | "workbooks"
                    | "windows"
                    | "activewindow"
                    | "activesheet"
                    | "activeworkbook"
                    | "calculate"
                    | "calculatefull"
                    | "calculatefullrebuild"
                    | "calculationstate"
                    | "names"
                    | "activecell"
                    | "selection",
                    _,
                ) => self.global(name, arguments),
                ("enableevents", []) => Ok(Some(Value::Boolean(*self.events_enabled))),
                ("displayalerts", []) => Ok(Some(Value::Boolean(self.display_alerts))),
                ("statusbar", []) => Ok(Some(self.ranges.status_bar.value())),
                ("cutcopymode", []) => Ok(Some(
                    self.clipboard
                        .as_ref()
                        .map_or(Value::Boolean(false), range_clipboard::RangeClipboard::mode),
                )),
                ("international", arguments) => self.international(arguments).map(Some),
                ("calculatebeforesave", []) => Ok(Some(Value::Boolean(
                    self.staged.presentation().workbook.as_deref()
                        .is_some_and(|book| book.calc_on_save),
                ))),
                ("iteration" | "maxiterations" | "maxchange", []) => {
                    let book = self.staged.presentation().workbook.as_deref()
                        .ok_or_else(|| HostError::new(1004, "The calculation workbook is unavailable"))?;
                    let value = match name {
                        "iteration" => Value::Boolean(book.iterate),
                        "maxiterations" => Value::Long(i32::try_from(book.max_iterations)
                            .map_err(|_| HostError::new(6, "MaxIterations overflow"))?),
                        _ => Value::Double(book.max_change.0),
                    };
                    Ok(Some(value))
                }
                ("calculation", []) => {
                    let mode = self
                        .staged
                        .presentation()
                        .workbook
                        .as_deref()
                        .map(|book| book.calc_mode);
                    Ok(Some(Value::Long(match mode {
                        Some(CalcMode::Manual) => XL_CALC_MANUAL,
                        Some(CalcMode::AutoNoTable) => XL_CALC_SEMIAUTOMATIC,
                        _ => XL_CALC_AUTOMATIC,
                    })))
                }
                _ if application_environment::handles(name) => self.ranges.environment.get(name, arguments),
                _ => Ok(None),
            };
        }
        if object == WORKBOOKS_OBJECT {
            return match (name, arguments) {
                ("item", []) => Err(HostError::new(449, "Workbooks.Item requires Index")),
                ("item", _) => self.workbooks(arguments),
                ("add", _) if self.ranges.isolated_addin || self.caller.is_some() || self.calculating_project.is_some() => {
                    Err(HostError::new(1004, "Workbooks.Add is unavailable in this execution context"))
                }
                ("add", _) => self.ranges.opened_workbooks.add(&self.book_name, arguments),
                ("open", _) if self.ranges.isolated_addin || self.caller.is_some() => {
                    Err(HostError::new(1004, "Workbooks.Open is unavailable from an isolated add-in"))
                }
                ("open", _) => {
                    let code_page = self.ansi_code_page();
                    self.ranges.opened_workbooks.open(self.book_path.as_deref(), arguments, code_page).map(Some)
                }
                ("opentext", _) if self.ranges.isolated_addin || self.caller.is_some() || self.calculating_project.is_some() => {
                    Err(HostError::new(1004, "OpenText is unavailable in this macro context"))
                }
                ("opentext", _) => {
                    let code_page = self.ansi_code_page();
                    let local = address_flag(arguments.get(17), false)?;
                    let numbers = local.then(|| ibis_calc::input::ImportNumberOptions {
                        decimal: international::separator(self, 3, '.'),
                        group: international::separator(self, 4, ','),
                        trailing_minus: false,
                    });
                    self.ranges.opened_workbooks.open_text(self.book_path.as_deref(), arguments, code_page, numbers).map(|_| Some(Value::Empty))
                }
                ("count", []) => {
                    if let Some(caller) = &mut self.caller {
                        return caller.host.member(WORKBOOKS_OBJECT, "count", &[]);
                    }
                    let count = i32::from(!self.ranges.isolated_addin)
                        + self.ranges.opened_workbooks.handles().count() as i32;
                    Ok(Some(Value::Long(count)))
                }
                ("creator", []) => Ok(Some(Value::Long(XL_CREATOR_CODE))),
                ("application" | "parent", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
                ("count" | "creator" | "application" | "parent", _) => Err(HostError::new(450, "Workbooks properties take no arguments")),
                _ => Ok(None),
            };
        }
        if object == WINDOW_OBJECT || object == WINDOWS_OBJECT {
            return self.window_member(object, name, arguments);
        }
        if object == WORKBOOK_OBJECT {
            return match (name, arguments) {
                ("runautomacros", _) => Ok(Some(Value::Empty)),
                ("linksources", arguments) => self.workbook_link_sources(arguments),
                ("updatelink", arguments) => self.workbook_update_link(arguments),
                ("breaklink", arguments) => self.workbook_break_link(arguments),
                ("changelink", arguments) => self.workbook_change_link(arguments),
                #[cfg(not(target_family = "wasm"))]
                ("savecopyas", arguments) => self.save_workbook_copy(arguments).map(Some),
                ("save", arguments) => self.workbook_save(arguments),
                ("saveas", arguments) => self.workbook_save_as(arguments),
                #[cfg(not(target_family = "wasm"))]
                ("exportasfixedformat", _) => self.export_as_fixed_format(None, None, arguments),
                ("printout", _) => self.print_out(None, arguments),
                ("printpreview", _) => self.print_preview(None, arguments),
                ("pivotcaches", arguments) => self.workbook_pivot_caches(arguments),
                ("iconsets", []) => Ok(Some(ConditionObject::IconSets.value())),
                ("iconsets", arguments) => self.condition_member(ConditionObject::IconSets, "item", arguments),
                ("parent", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
                ("creator", []) => Ok(Some(Value::Long(XL_CREATOR_CODE))),
                ("worksheets", _) => self.worksheets(arguments),
                ("sheets", _) => self.sheet_tabs(arguments),
                ("windows", _) => self.windows(arguments),
                ("names", _) => self.names(None, arguments),
                ("colors", _) => self.workbook_palette_colors(arguments),
                ("protect" | "unprotect" | "protectstructure" | "protectwindows", _) => {
                    self.workbook_protection_member(name, arguments)
                }
                ("saved", []) => Ok(Some(Value::Boolean(
                    self.saved_at_last_edit().unwrap_or_else(|| !self.document.is_dirty() && self.commands.is_empty()),
                ))),
                ("saved", _) => Err(HostError::new(450, "Workbook.Saved takes no arguments")),
                ("precisionasdisplayed", []) => Ok(Some(Value::Boolean(
                    self.staged.presentation().workbook.as_ref()
                        .is_some_and(|book| !book.full_precision),
                ))),
                ("date1904", []) => Ok(Some(Value::Boolean(
                    self.staged
                        .presentation()
                        .workbook
                        .as_ref()
                        .is_some_and(|book| book.date1904),
                ))),
                ("isaddin", []) => Ok(Some(Value::Boolean(
                    self.staged
                        .presentation()
                        .workbook
                        .as_ref()
                        .is_some_and(|book| book.is_add_in),
                ))),
                ("fileformat", []) => workbook_input::file_format(self.ranges.workbook_source.as_deref())
                    .map(|format| Some(Value::Long(format))),
                ("name", []) => Ok(Some(Value::Text(self.book_name.clone()))),
                ("customdocumentproperties", arguments) => self.custom_document_properties(arguments),
                ("builtindocumentproperties", arguments) => self.builtin_document_properties(arguments),
                ("codename", []) => Ok(Some(Value::Text(
                    self.ranges
                        .workbook_code_name
                        .clone()
                        .unwrap_or_else(|| "ThisWorkbook".into()),
                ))),
                ("fullname", []) => Ok(Some(Value::Text(
                    self.book_path.as_ref().unwrap_or(&self.book_name).clone(),
                ))),
                ("path", []) => {
                    let parent = self
                        .book_path
                        .as_deref()
                        .and_then(|path| std::path::Path::new(path).parent())
                        .and_then(std::path::Path::to_str)
                        .unwrap_or_default();
                    Ok(Some(Value::Text(parent.into())))
                }
                ("activate", []) if !self.ranges.isolated_addin => {
                    self.ranges.opened_workbooks.active = None;
                    Ok(Some(Value::Empty))
                }
                ("activate", []) => Err(HostError::new(1004, "Cannot activate an add-in window")),
                ("activate", _) => Err(HostError::new(450, "Workbook.Activate takes no arguments")),
                ("activesheet", []) => Ok(Some(Value::Object(
                    self.worksheet_object(self.active_worksheet),
                ))),
                ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
                _ => Ok(None),
            };
        }
        if object == WORKSHEETS_OBJECT {
            return match (name, arguments) {
                ("add", arguments) => self.add_worksheets(arguments),
                ("item", [] | [Value::Missing]) => {
                    Err(HostError::new(449, "Worksheets.Item requires Index"))
                }
                ("item", [_]) => self.worksheets(arguments),
                ("item", _) => Err(HostError::new(450, "Worksheets.Item takes one index")),
                ("parent", []) => Ok(Some(Value::Object(WORKBOOK_OBJECT))),
                ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
                ("count", []) => Ok(Some(Value::Long(
                    ibis_doc_model::sheet_calc::worksheet_tabs(self.staged.presentation()).count() as i32,
                ))),
                _ => Ok(None),
            };
        }
        if object == SHEETS_OBJECT {
            return match (name, arguments) {
                ("item", []) => Err(HostError::new(449, "Sheets.Item requires Index")),
                ("item", _) => self.sheet_tabs(arguments),
                ("add", _) => self.add_worksheets(arguments),
                ("parent", []) => Ok(Some(Value::Object(WORKBOOK_OBJECT))),
                ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
                ("creator", []) => Ok(Some(Value::Long(XL_CREATOR_CODE))),
                ("count", []) => Ok(Some(Value::Long(self.staged.presentation().workbook
                    .as_ref().map_or(0, |book| book.sheets.len() as i32)))),
                _ => Ok(None),
            };
        }
        if let Some(worksheet) = self.bound_worksheet(object) {
            return self.worksheet_member(worksheet, name, arguments);
        }
        if let Some(worksheet) = self.edit_ranges_sheet(object) {
            return self.edit_ranges_member(worksheet, name, arguments);
        }
        if self.ranges.edit_ranges.contains(object) {
            return self.edit_range_member(object, name, arguments);
        }
        if let Some(worksheet) = self.worksheet_from_protection(object) {
            return self.protection_option(worksheet, name, arguments);
        }
        if let Some(worksheet) = self.worksheet_tab_sheet(object) {
            return self.worksheet_tab_member(worksheet, name, arguments);
        }
        if let Some(worksheet) = self.outline_worksheet(object) {
            return self.outline_member(worksheet, name, arguments);
        }
        if let Some(worksheet) = self.page_setup_worksheet(object) {
            return self.page_setup_member(worksheet, name, arguments);
        }
        if let Some(page) = self.print_page_object(object) {
            return self.print_page_member(page, name, arguments);
        }
        if let Some(sheet) = self.names_scope(object) {
            return self.names_member(sheet, name, arguments);
        }
        if self.name_key(object).is_some() {
            return self.name_member(object, name, arguments);
        }
        if let Some(sheet) = self.chart_collection_sheet(object) {
            return self.chart_collection_member(sheet, name, arguments);
        }
        if self.chart_type(object).is_some() {
            return self.chart_member(object, name, arguments);
        }
        if let Some(condition) = ConditionObject::decode(object) {
            return self.condition_member(condition, name, arguments);
        }
        if let Some(range) = range_format::display_format_range(object) {
            return self.display_format_member(range, name, arguments);
        }
        if let Some((kind, range, display)) = RangeFormat::from_object(object) {
            return self.range_format_member(kind, range, name, display, arguments);
        }
        if let Some(borders) = Borders::from_object(object) {
            return self.border_member(borders, name, arguments);
        }
        if let Some(range) = validation::from_object(object) {
            return self.validation_member(range, name, arguments);
        }
        let range = self.range(object)?;
        if name == "borders" && range.view != RangeView::Areas {
            return Borders::new(object).indexed(arguments).map(Some);
        }
        if name == "name" && range.view != RangeView::Areas {
            return self.range_name(&range, arguments).map(Some);
        }
        if name == "item" && range.view != RangeView::Areas {
            return self.range_item(&range, arguments);
        }
        if matches!(name, "find" | "findnext" | "findprevious") && range.view != RangeView::Areas {
            return self.find_in_range(object, name, arguments);
        }
        if name == "specialcells" && range.view != RangeView::Areas {
            return self.special_cells(object, arguments);
        }
        if matches!(name, "hasarray" | "currentarray" | "formulaarray")
            && range.view != RangeView::Areas
        {
            return self.legacy_array_member(&range, name, arguments);
        }
        if matches!(name, "rowdifferences" | "columndifferences") && range.view != RangeView::Areas
        {
            return self.range_differences(object, arguments, name == "rowdifferences");
        }
        if matches!(
            name,
            "directprecedents" | "directdependents" | "precedents" | "dependents"
        ) && range.view != RangeView::Areas
        {
            if !arguments.is_empty() {
                return Err(HostError::new(
                    450,
                    "The dependency property takes no arguments",
                ));
            }
            return self.range_dependencies(
                &range,
                matches!(name, "directprecedents" | "precedents"),
                !name.starts_with("direct"),
            );
        }
        if name == "cells" && range.view != RangeView::Areas {
            return if arguments.is_empty() {
                self.register_range(range.worksheet, range.areas, RangeView::Cells)
            } else {
                self.range_item(
                    &RangeObject {
                        view: RangeView::Cells,
                        ..range
                    },
                    arguments,
                )
            };
        }
        if name == "hyperlinks" && range.view != RangeView::Areas {
            return self.hyperlinks(range_hyperlinks::Scope::Range(object), arguments);
        }
        if name == "pivottable" && range.view != RangeView::Areas {
            if !arguments.is_empty() {
                return Err(HostError::new(450, "Range.PivotTable takes no arguments"));
            }
            return self.range_pivot_table(&range).map(Some);
        }
        if name == "listobject" && range.view != RangeView::Areas {
            if !arguments.is_empty() {
                return Err(HostError::new(450, "Range.ListObject takes no arguments"));
            }
            return self.range_list_object(&range);
        }
        if name == "sort" && range.view != RangeView::Areas {
            return self.sort_range(&range, None, arguments);
        }
        if name == "autofill" && range.view != RangeView::Areas {
            return self.autofill_range(&range, arguments);
        }
        if name == "autofilter" && range.view != RangeView::Areas {
            return self.filter_range(&range, arguments);
        }
        if name == "createnames" && range.view != RangeView::Areas {
            self.create_range_names(&range, arguments)?;
            return Ok(Some(Value::Empty));
        }
        if name == "listnames" && range.view != RangeView::Areas {
            self.list_range_names(&range, arguments)?;
            return Ok(Some(Value::Empty));
        }
        if name == "insertindent" && range.view != RangeView::Areas {
            self.insert_range_indent(&range, arguments)?;
            return Ok(Some(Value::Empty));
        }
        if matches!(name, "subtotal" | "removesubtotal") && range.view != RangeView::Areas {
            return self.range_subtotal(range.worksheet, &range.areas, name == "removesubtotal", arguments).map(Some);
        }
        if name == "consolidate" && range.view != RangeView::Areas {
            return self.consolidate_range(&range, arguments);
        }
        if name == "advancedfilter" && range.view != RangeView::Areas {
            return self.advanced_filter(&range, arguments);
        }
        if name == "removeduplicates" && range.view != RangeView::Areas {
            return self.remove_range_duplicates(&range, None, arguments);
        }
        if name == "delete" && range.view != RangeView::Areas {
            return self.delete_range_cells(&range, None, arguments);
        }
        if name == "insert" && range.view != RangeView::Areas {
            return self.insert_range_cells(&range, None, arguments);
        }
        if name == "replace" && range.view != RangeView::Areas {
            return self.replace_in_range(object, arguments);
        }
        if range.view != RangeView::Areas {
            if let Some(direction) = range_fill_direction(name, arguments)? {
                return self.fill_range(&range, direction);
            }
        }
        let worksheet = range.worksheet;
        let areas = range.areas;
        match (range.view, name) {
            (view, "rows" | "columns") if view != RangeView::Areas => {
                return self.range_axis(
                    worksheet,
                    areas[0],
                    if name == "rows" {
                        RangeView::Rows
                    } else {
                        RangeView::Columns
                    },
                    arguments,
                );
            }
            _ => {}
        }
        match (range.view == RangeView::Areas, name, arguments) {
            (false, "end", arguments) => {
                let cell = range_end_cell(self.sheet(worksheet)?, areas[0], arguments)?;
                return self.register_range(worksheet, Arc::from([cell]), RangeView::Cells);
            }
            (true, "count", []) => return Ok(Some(Value::Long(areas.len() as i32))),
            (true, "creator", []) => return Ok(Some(Value::Long(XL_CREATOR_CODE))),
            (true, "application", []) => return Ok(Some(Value::Object(APPLICATION_OBJECT))),
            (true, "parent", []) => {
                return Ok(range.areas_parent.map(Value::Object));
            }
            (true, "item", [] | [Value::Missing]) | (false, "areas", [Value::Missing]) => {
                return Err(HostError::new(449, "Areas.Item requires Index"));
            }
            (true, "item", [index]) | (false, "areas", [index]) => {
                let index = excel_index(index, areas.len() as u32 - 1)?;
                return self.register_range(
                    worksheet,
                    Arc::from([areas[index as usize]]),
                    RangeView::Cells,
                );
            }
            (true, "item" | "count" | "creator" | "application" | "parent", _) => {
                return Err(HostError::new(
                    450,
                    "Wrong number of arguments for Areas member",
                ));
            }
            (true, _, _) => return Ok(None),
            (false, "areas", []) => {
                return self.insert_range(RangeObject {
                    worksheet,
                    areas,
                    view: RangeView::Areas,
                    areas_parent: Some(object),
                });
            }
            (false, "range", _) => {
                return self.range_from_arguments(worksheet, Some(areas[0]), arguments);
            }
            (false, "parent" | "worksheet", []) => {
                return Ok(Some(Value::Object(self.worksheet_object(worksheet))));
            }
            (false, "merge", [] | [_]) => {
                let across = address_flag(arguments.first(), false)?;
                self.merge_cells(worksheet, &areas, across)?;
                return Ok(Some(Value::Empty));
            }
            (false, "borderaround", _) => {
                return self.outline_range_border(&RangeObject { areas, ..range }, arguments);
            }
            (false, "table", _) => {
                return self.create_data_table(worksheet, &areas, arguments);
            }
            (false, "goalseek", _) => {
                return self.range_goal_seek(&RangeObject { areas, ..range }, arguments);
            }
            (false, "texttocolumns", _) => {
                return self.text_to_columns(&RangeObject { areas, ..range }, arguments);
            }
            (false, "autofit", _) => {
                return self.autofit_range(&RangeObject { areas, ..range }, arguments);
            }
            (false, "characters", _) => {
                let [area] = areas.as_ref() else {
                    return Err(HostError::new(1004, "Characters requires a single cell"));
                };
                if area.first_row != area.last_row || area.first_column != area.last_column {
                    return Err(HostError::new(1004, "Characters requires a single cell"));
                }
                return self.range_characters(worksheet, area.first_row, area.first_column, arguments);
            }
            #[cfg(not(target_family = "wasm"))]
            (false, "exportasfixedformat", _) => {
                let [area] = areas.as_ref() else {
                    return Err(HostError::new(1004, "Publishing requires a contiguous range"));
                };
                return self.export_as_fixed_format(Some(worksheet), Some(*area), arguments);
            }
            (false, "cut", [] | [_]) => {
                self.cut_to_range(worksheet, &areas, arguments.first())?;
                return Ok(Some(Value::Empty));
            }
            #[cfg(windows)]
            (false, "copyfromrecordset", arguments) => return self.copy_from_recordset(object, arguments),
            (false, "copy", [] | [_]) => {
                return self.copy_range(worksheet, &areas, arguments.first());
            }
            (false, "pastespecial", [..]) if arguments.len() <= 4 => {
                return self.paste_copied_range(worksheet, &areas, arguments);
            }
            (false, "unmerge", []) => {
                self.unmerge_cells(worksheet, &areas)?;
                return Ok(Some(Value::Empty));
            }
            (false, "application", []) => return Ok(Some(Value::Object(APPLICATION_OBJECT))),
            (false, "address" | "addresslocal", [..]) if arguments.len() <= 5 => {
                let address = format_range_address(
                    &areas, arguments,
                    (name == "addresslocal").then(|| formula_local::Separators::for_host(self)),
                    || {
                        let presentation = self.staged.presentation();
                        let sheet = presentation.slide(worksheet)
                            .and_then(|slide| slide.name.as_deref())
                            .or_else(|| {
                                ibis_doc_model::sheet_calc::worksheet_tabs(presentation)
                                    .find_map(|(id, name)| (id == Some(worksheet)).then_some(name))
                            })
                            .ok_or_else(|| HostError::new(1004, "The worksheet name is unavailable"))?;
                        Ok((self.book_name.as_str(), sheet))
                    },
                    |handle| Ok(self.range(handle)?.areas[0]),
                )?;
                return Ok(Some(Value::Text(address)));
            }
            (false, "offset" | "resize", [..]) if arguments.len() <= 2 => {
                let adjusted = adjusted_range(&areas, name == "resize", arguments)?;
                return self.register_range(worksheet, adjusted.into(), RangeView::Cells);
            }
            (false, "formatconditions", arguments) => {
                let collection = ConditionObject::Collection(object);
                return if arguments.is_empty() {
                    Ok(Some(collection.value()))
                } else {
                    self.condition_member(collection, "item", arguments)
                };
            }
            (false, "value", arguments) => range_value_arguments(arguments)?,
            (false, "notetext", arguments) => {
                return self.range_note_text(worksheet, areas[0], arguments);
            }
            (false, "comment", []) => return self.range_comment(worksheet, areas[0]),
            (false, "commentthreaded", []) => return self.range_threaded_comment(worksheet, areas[0]),
            (false, "addcomment", arguments) => {
                return self.range_add_comment(worksheet, areas[0], arguments);
            }
            (_, _, [_first, ..]) => {
                return Err(HostError::new(450, "This Range member takes no arguments"));
            }
            _ => {}
        }
        let count = || match range.view {
            RangeView::Rows => u64::from(areas[0].last_row - areas[0].first_row + 1),
            RangeView::Columns => u64::from(areas[0].last_column - areas[0].first_column + 1),
            _ => areas.iter().map(|&area| range_count(area)).sum::<u64>(),
        };
        let (row, column) = (areas[0].first_row, areas[0].first_column);
        let canonical_name = formula_local::canonical_member(name);
        let name = canonical_name.unwrap_or(name);
        match name {
            "row" if range.view != RangeView::Areas => {
                return Ok(Some(Value::Long(row as i32 + 1)));
            }
            "column" if range.view != RangeView::Areas => {
                return Ok(Some(Value::Long(column as i32 + 1)));
            }
            "count" => {
                let count = i32::try_from(count())
                    .map_err(|_| HostError::new(6, "Range.Count overflow"))?;
                return Ok(Some(Value::Long(count)));
            }
            "countlarge" => {
                #[cfg(target_pointer_width = "64")]
                let value = Value::LongLong(count() as i64);
                #[cfg(not(target_pointer_width = "64"))]
                let value = Value::Double(count() as f64);
                return Ok(Some(value));
            }
            _ if let Some(property) = RangeStyleProperty::from_member(name) => {
                return self
                    .range_style_property(worksheet, &areas, property)
                    .map(Some);
            }
            "width" | "height" | "top" | "left" if range.view != RangeView::Areas => {
                let axis = if matches!(name, "height" | "top") {
                    Axis::Rows
                } else {
                    Axis::Columns
                };
                return self
                    .geometry_points(worksheet, areas[0], axis, matches!(name, "top" | "left"))
                    .map(Some);
            }
            "next" | "previous" if range.view != RangeView::Areas => {
                let cell = self.adjacent_cell(worksheet, row, column, name == "next")?;
                return self.register_range(worksheet, Arc::from([cell]), RangeView::Cells);
            }
            "mergearea" if range.view != RangeView::Areas => {
                if areas.len() != 1 || range_count(areas[0]) != 1 {
                    return Err(HostError::new(1004, "MergeArea requires a single cell"));
                }
                let merged = self
                    .sheet(worksheet)?
                    .merge_at(row, column)
                    .unwrap_or(areas[0]);
                return self.register_range(worksheet, Arc::from([merged]), RangeView::Cells);
            }
            "mergecells" if range.view != RangeView::Areas => {
                return merged_cell_state(self.sheet(worksheet)?, &areas).map(Some);
            }
            "currentregion" if range.view != RangeView::Areas => {
                let sheet = self.sheet(worksheet)?;
                if sheet.protection.is_some() {
                    return Err(HostError::new(
                        1004,
                        "CurrentRegion requires an unprotected worksheet",
                    ));
                }
                let region = sheet.current_region(row, column);
                return self.register_range(worksheet, Arc::from([region]), RangeView::Cells);
            }
            "spillparent" | "spillingtorange" if range.view != RangeView::Areas => {
                let result = spill_region(self.sheet(worksheet)?, &areas, name)?;
                return self.register_range(worksheet, Arc::from([result]), RangeView::Cells);
            }
            "hasspill" if range.view != RangeView::Areas => {
                return spill_state(self.sheet(worksheet)?, &areas).map(Some);
            }
            "row" => return Ok(Some(Value::Long(row as i32 + 1))),
            "column" => return Ok(Some(Value::Long(column as i32 + 1))),
            "entirerow" | "entirecolumn" if range.view != RangeView::Areas => {
                let expanded = entire_axes(&areas, name == "entirerow");
                return self.register_range(worksheet, expanded.into(), RangeView::Cells);
            }
            "rowheight" | "columnwidth" | "usestandardheight" | "usestandardwidth"
                if range.view != RangeView::Areas =>
            {
                if !arguments.is_empty() {
                    return Err(HostError::new(450, "Range size takes no arguments"));
                }
                let axis = if matches!(name, "rowheight" | "usestandardheight") {
                    Axis::Rows
                } else {
                    Axis::Columns
                };
                let standard = matches!(name, "usestandardheight" | "usestandardwidth");
                return self.axis_size(worksheet, &areas, axis, standard).map(Some);
            }
            "hidden" | "outlinelevel" if range.view != RangeView::Areas => {
                if !arguments.is_empty() {
                    return Err(HostError::new(450, "Range property takes no arguments"));
                }
                let sheet = self.sheet(worksheet)?;
                return if name == "hidden" {
                    axis_visibility::axis_visibility(sheet, range.view, &areas)
                } else {
                    outline::outline_level(sheet, range.view, &areas)
                }.map(Some);
            }
            "showdetail" if range.view != RangeView::Areas => {
                if !arguments.is_empty() {
                    return Err(HostError::new(450, "Range.ShowDetail takes no arguments"));
                }
                return self.outline_detail(&RangeObject { areas, ..range }, None).map(Some);
            }
            "autooutline" if range.view != RangeView::Areas => {
                return self.auto_outline(&RangeObject { areas, ..range }, arguments);
            }
            "clearoutline" if range.view != RangeView::Areas => {
                if !arguments.is_empty() {
                    return Err(HostError::new(450, "Range.ClearOutline takes no arguments"));
                }
                return self.clear_outline(worksheet).map(Some);
            }
            "group" | "ungroup" if range.view != RangeView::Areas => {
                let change = if name == "group" {
                    outline::Change::Group
                } else {
                    outline::Change::Ungroup
                };
                self.change_outline(&RangeObject { areas, ..range }, change)?;
                return Ok(Some(Value::Empty));
            }
            "select" | "activate" if range.view != RangeView::Areas => {
                if !arguments.is_empty() {
                    return Err(HostError::new(450, "Range selection takes no arguments"));
                }
                if name == "activate" {
                    self.activate_range(worksheet, &areas)?;
                } else {
                    self.select_range(worksheet, &areas)?;
                }
                return Ok(Some(Value::Empty));
            }
            "clearcomments" | "clearnotes" | "clearhyperlinks" if range.view != RangeView::Areas => {
                if !arguments.is_empty() {
                    return Err(HostError::new(
                        450,
                        "Range annotation clearing takes no arguments",
                    ));
                }
                self.clear_range_annotations(worksheet, &areas, name)?;
                return Ok(Some(Value::Empty));
            }
            "dirty" if range.view != RangeView::Areas => {
                if !arguments.is_empty() {
                    return Err(HostError::new(450, "Range.Dirty takes no arguments"));
                }
                self.execute_recalculating(SheetCommand::DirtyRange {
                    sheet: worksheet,
                    ranges: areas.to_vec(),
                })?;
                return Ok(Some(Value::Empty));
            }
            "calculate" | "calculaterowmajororder" if range.view != RangeView::Areas => {
                self.execute_recalculating(SheetCommand::CalculateRange {
                    sheet: worksheet,
                    ranges: areas.to_vec(),
                    row_major: name == "calculaterowmajororder",
                })?;
                return Ok(Some(Value::Empty));
            }
            "clear" | "clearcontents" if range.view != RangeView::Areas => {
                self.clear_range(worksheet, &areas, name == "clearcontents")?;
                return Ok(Some(Value::Empty));
            }
            "clearformats" if range.view != RangeView::Areas => {
                if !arguments.is_empty() {
                    return Err(HostError::new(450, "Range.ClearFormats takes no arguments"));
                }
                self.apply_range_format(
                    &RangeObject {
                        worksheet,
                        areas,
                        view: range.view,
                        areas_parent: None,
                    },
                    None,
                )?;
                return Ok(Some(Value::Empty));
            }
            "displayformat" if arguments.is_empty() => return Ok(Some(range_format::display_format_object(object))),
            "displayformat" => return Err(HostError::new(450, "DisplayFormat takes no arguments")),
            "font" => return Ok(Some(RangeFormat::Font.object(object))),
            "interior" => return Ok(Some(RangeFormat::Interior.object(object))),
            "validation" => return Ok(Some(validation::object(object))),
            "hasformula" => return formula_state(self.sheet(worksheet)?, &areas).map(Some),
            "numberformat" | "numberformatlocal" | "text" | "locked" | "formulahidden" => {
                let sheet = self.sheet(worksheet)?;
                if areas.iter().copied().map(range_count).sum::<u64>() > MAX_RANGE_INSPECT_CELLS {
                    return Err(HostError::new(28, "VBA range inspection limit exceeded"));
                }
                let default_style = self
                    .staged
                    .presentation()
                    .workbook
                    .as_ref()
                    .and_then(|book| book.default_style.as_ref());
                let fallback = ibis_doc_model::CellStyle::default();
                let default_style = default_style.unwrap_or(&fallback);
                let cell_style = |row, column| {
                    sheet
                        .cell(row, column)
                        .and_then(|cell| sheet.styles.get(cell.style as usize))
                        .unwrap_or(default_style)
                };
                if matches!(name, "locked" | "formulahidden") {
                    return Ok(Some(range_protection_flag(sheet, &areas, default_style, name)));
                }
                let format_at = |row, column| cell_style(row, column).number_format.as_str();
                let first_format = format_at(row, column);
                if matches!(name, "numberformat" | "numberformatlocal") {
                    let same = range_cells(&areas).all(|(r, c)| format_at(r, c) == first_format);
                    return Ok(Some(if same {
                        Value::Text(if name == "numberformatlocal" {
                            number_format_local::localize(self, first_format)
                        } else {
                            first_format.into()
                        })
                    } else {
                        Value::Null
                    }));
                }
                let date1904 = self.staged.presentation().workbook.as_ref()
                    .is_some_and(|book| book.date1904);
                let separators = self.ranges.number_separators.display(self);
                return range_display_text(sheet, &areas, default_style, date1904, separators).map(Some);
            }
            "value" | "value2" | "formula" | "formula2" | "formular1c1" | "formula2r1c1" => {}
            _ => return Ok(None),
        }
        let sheet = self.sheet(worksheet)?;
        let workbook = self.staged.presentation().workbook.as_deref();
        let separators = canonical_name.map(|_| formula_local::Separators::for_host(self));
        read_range_values(sheet, workbook, areas[0], name, separators)
    }

    fn collection_items(&mut self, object: ObjectHandle) -> Result<Option<Vec<Value>>, HostError> {
        if let Some(items) = self.ranges.file_dialogs.collection_items(object) {
            return Ok(Some(items));
        }
        if self.ranges.file_system_objects.folder_object_type(object).is_some() {
            return self.ranges.file_system_objects.folder_collection_items(object, self.book_path.as_deref());
        }
        if self.ranges.opened_workbooks.class(object).is_some() {
            return self.ranges.opened_workbooks.enumerate(object);
        }

        if addins::is_caller_object(object) {
            return self.caller.as_mut().ok_or_else(addins::caller_closed)?
                .collection_items(object);
        }
        if object == addins::COLLECTION {
            return Ok(Some(self.enumerate_addins()));
        }
        if let Some(target) = self.ranges.program_forms.target(object)? {
            return self.with_program_form(target.instance, |host| host.collection_items(target.local))?
                .map(|values| values.into_iter().map(|value| {
                    self.ranges.program_forms.wrap(target.instance, Some(value)).map(Option::unwrap)
                }).collect())
                .transpose();
        }
        if self.point_object_type(object) == Some("Points") {
            return self.enumerate_chart_points(object);
        }
        if let Some(labels) = self.enumerate_data_labels(object)? {
            return Ok(Some(labels));
        }
        if let Some(pivot) = self.ranges.pivots.get(object).cloned() {
            return self.enumerate_pivot(pivot);
        }
        match self.ranges.shapes.get(object) {
            Some(shapes::Object::Collection(sheet)) => return self.enumerate_shapes(sheet).map(Some),
            Some(shapes::Object::Range(sheet, index)) => return self.enumerate_shape_range(sheet, index).map(Some),
            _ => {}
        }
        match ConditionObject::decode(object) {
            Some(ConditionObject::ScaleCriteria(index)) => return self.enumerate_color_scale_criteria(index).map(Some),
            Some(ConditionObject::Collection(range)) => return self.enumerate_conditions(range).map(Some),
            Some(ConditionObject::IconSets) => return self.enumerate_icon_sets(None).map(Some),
            Some(ConditionObject::IconSet(index)) => return Ok(Some(Self::enumerate_icons(index))),
            Some(ConditionObject::IconCriteria(index)) => return self.enumerate_icon_sets(Some(index)).map(Some),
            _ => {}
        }
        if object == document_properties::BUILTINS {
            return Ok(Some(self.enumerate_builtin_properties()));
        }
        if object == document_properties::COLLECTION {
            return self.enumerate_document_properties();
        }
        #[cfg(windows)]
        if self.ranges.automation.contains(object) {
            return self.ranges.automation.collection_items(object);
        }
        if object == WORKBOOKS_OBJECT {
            if let Some(caller) = &mut self.caller {
                return caller.enumerate_workbooks();
            }
            let current = (!self.ranges.isolated_addin).then_some(WORKBOOK_OBJECT);
            return Ok(Some(current.into_iter().chain(self.ranges.opened_workbooks.handles())
                .map(Value::Object).collect()));
        }
        if object == WINDOWS_OBJECT {
            return Ok(Some(vec![Value::Object(WINDOW_OBJECT)]));
        }
        if object == SHEETS_OBJECT {
            let Some(book) = &self.staged.presentation().workbook else {
                return Ok(Some(Vec::new()));
            };
            if book.sheets.len() > MAX_RANGE_OBJECTS {
                return Err(HostError::new(28, "Too many sheets to enumerate"));
            }
            let ids = book.sheets.iter().map(|entry| {
                entry.worksheet_id().filter(|_| !entry.other)
                    .ok_or_else(|| HostError::new(438, "This sheet type is unavailable to VBA"))
            }).collect::<Result<Vec<_>, _>>()?;
            return Ok(Some(ids.into_iter().map(|id| Value::Object(self.worksheet_object(id))).collect()));
        }
        if object == WORKSHEETS_OBJECT {
            let sheets: Vec<_> = ibis_doc_model::sheet_calc::worksheet_tabs(self.staged.presentation())
                .filter_map(|(id, _)| id)
                .take(MAX_RANGE_OBJECTS + 1)
                .collect();
            if sheets.len() > MAX_RANGE_OBJECTS {
                return Err(HostError::new(28, "Too many worksheets to enumerate"));
            }
            return Ok(Some(
                sheets
                    .into_iter()
                    .map(|sheet| Value::Object(self.worksheet_object(sheet)))
                    .collect(),
            ));
        }
        if let Some(sheet) = self.names_scope(object) {
            return self.enumerate_names(sheet);
        }
        if let Some(sheet) = self.edit_ranges_sheet(object) {
            return self.enumerate_edit_ranges(sheet);
        }
        if let Some(sheet) = self.comments_worksheet(object) {
            return self.enumerate_comments(sheet);
        }
        if let Some(threaded_comments::ThreadObject::Collection(scope)) = self.ranges.threads.get(object).cloned() {
            return self.enumerate_thread_collection(scope);
        }
        if let Some(scope) = self.hyperlinks_scope(object) {
            return self.enumerate_hyperlinks(scope);
        }
        if let Some(sheet) = self.list_objects_sheet(object) {
            return self.enumerate_tables(sheet);
        }
        if let Some(part) = self.ranges.tables.parts.part(object) {
            return self.enumerate_list_parts(part);
        }
        if let Some(sheet) = self.chart_collection_sheet(object) {
            return self.enumerate_chart_objects(sheet);
        }
        if let Some(scope) = self.series_collection_scope(object) {
            return self.enumerate_chart_series(scope);
        }
        if let Some(chart) = self.chart_group_collection(object) {
            return self.enumerate_chart_groups(chart);
        }
        if let Some(chart) = self.axis_collection(object) {
            return self.enumerate_chart_axes(chart);
        }
        if let Some((owner, auto_filter::FilterObject::Filters)) = self.filter_object(object) {
            return self.enumerate_filters(owner);
        }
        if let Some(sort_objects::Object::Fields(index)) = self.ranges.sorts.find(object) {
            return self.sort_field_items(index);
        }
        if let Some(strip) = tab_strip::collection(object) {
            return self.enumerate_tabs(strip);
        }
        if let Some(parent) = self.control_collection_parent(object) {
            return Ok(self.form.as_ref().map(|form| {
                form.child_controls(parent)
                    .map(|(index, _)| {
                        Value::Object(ObjectHandle(CONTROL_HANDLE_MASK | index as u64))
                    })
                    .collect()
            }));
        }
        if object.0 >= self.ranges.entries.len() as u64 {
            return Ok(None);
        }
        let range = self.range(object)?;
        let items = match range.view {
            RangeView::Areas => range.areas.to_vec(),
            RangeView::Rows => {
                let area = range.areas[0];
                (area.first_row..=area.last_row)
                    .take(MAX_RANGE_OBJECTS + 1)
                    .map(|row| corners(row, area.first_column, row, area.last_column))
                    .collect()
            }
            RangeView::Columns => {
                let area = range.areas[0];
                (area.first_column..=area.last_column)
                    .take(MAX_RANGE_OBJECTS + 1)
                    .map(|column| corners(area.first_row, column, area.last_row, column))
                    .collect()
            }
            RangeView::Cells => range
                .areas
                .iter()
                .flat_map(|area| {
                    (area.first_row..=area.last_row).flat_map(move |row| {
                        (area.first_column..=area.last_column)
                            .map(move |column| corners(row, column, row, column))
                    })
                })
                .take(MAX_RANGE_OBJECTS + 1)
                .collect(),
        };
        if items.len() > MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "Too many Range elements to enumerate"));
        }
        let values = items
            .into_iter()
            .map(|area| {
                self.register_range(range.worksheet, Arc::from([area]), RangeView::Cells)
                    .and_then(|item| {
                        item.ok_or_else(|| HostError::new(1004, "Range element is unavailable"))
                    })
            })
            .collect::<Result<Vec<_>, _>>()?;
        Ok(Some(values))
    }

    fn default_member(
        &mut self,
        object: ObjectHandle,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if is_form_event_value(object) && arguments.is_empty() {
            return self.member(object, "value", arguments);
        }
        if matches!(file_dialog::FileDialogs::object_type(object), Some("FileDialogSelectedItems" | "FileDialogFilters"))
            && !arguments.is_empty()
        {
            return self.file_dialog_member(object, "item", arguments);
        }
        if matches!(self.ranges.file_system_objects.folder_object_type(object), Some("Files" | "Folders")) {
            return self.ranges.file_system_objects.folder_member(object, self.book_path.as_deref(), "item", arguments);
        }
        if self.ranges.opened_workbooks.class(object).is_some() {
            return self.ranges.opened_workbooks.default_member(object, arguments);
        }
        if addins::is_caller_object(object) {
            return self.caller.as_mut().ok_or_else(addins::caller_closed)?
                .default_member(object, arguments);
        }
        if object == addins::COLLECTION {
            return self.addin_member(object, "item", arguments);
        }
        if let Some(pivot @ pivot_tables::Object::Item(..)) = self.ranges.pivots.get(object).cloned()
            && arguments.is_empty()
        {
            return self.pivot_member(pivot, "value", arguments);
        }
        if let Some(target) = self.ranges.program_forms.target(object)? {
            return self.with_program_form(target.instance, |host| host.default_member(target.local, arguments))
                .and_then(|value| self.ranges.program_forms.wrap(target.instance, value));
        }
        if self.point_object_type(object) == Some("Points")
            || self.labels_identity(object).is_some()
        {
            return self.chart_member(object, "item", arguments);
        }
        #[cfg(windows)]
        if self.ranges.automation.contains(object) {
            return self.ranges.automation.member(object, "item", arguments);
        }
        if let Some(condition @ (ConditionObject::Collection(_) | ConditionObject::ScaleCriteria(_) | ConditionObject::IconCriteria(_) | ConditionObject::IconSets | ConditionObject::IconSet(_))) = ConditionObject::decode(object) {
            return self.condition_member(condition, "item", arguments);
        }
        if object == FORM_OBJECT && matches!(arguments, [Value::Text(_)]) {
            return self.form_member(object, "controls", arguments);
        }
        if object == WORKSHEETS_OBJECT
            || object == SHEETS_OBJECT
            || object == WORKBOOKS_OBJECT
            || object == WINDOWS_OBJECT
            || object == document_properties::COLLECTION
            || object == document_properties::BUILTINS
            || self.control_collection_parent(object).is_some()
            || self.names_scope(object).is_some()
            || self.edit_ranges_sheet(object).is_some()
            || self.comments_worksheet(object).is_some()
            || matches!(self.ranges.threads.get(object), Some(threaded_comments::ThreadObject::Collection(_)))
            || self.hyperlinks_scope(object).is_some()
            || self.list_objects_sheet(object).is_some()
            || self.ranges.pivots.get(object).is_some_and(pivot_tables::Object::is_collection)
            || self.ranges.shapes.get(object).is_some_and(shapes::Object::is_collection)
            || self
                .ranges
                .tables
                .parts
                .part(object)
                .is_some_and(|part| part.kind.is_collection())
            || self.chart_collection_sheet(object).is_some()
            || self.series_collection_scope(object).is_some()
            || self.chart_group_collection(object).is_some()
            || self.axis_collection(object).is_some()
            || matches!(
                self.filter_object(object),
                Some((_, auto_filter::FilterObject::Filters))
            )
            || matches!(self.ranges.sorts.find(object), Some(sort_objects::Object::Fields(_)))
            || Borders::from_object(object).is_some_and(Borders::is_collection)
        {
            self.member(object, "item", arguments)
        } else if tab_strip::collection(object).is_some() {
            let member = if arguments.is_empty() {
                "selecteditem"
            } else {
                "item"
            };
            self.tab_member(object, member, arguments)
        } else if let Some(index) = self.form_control_index(object)
            && arguments.is_empty()
            && let Some(strip) = &self.form.as_ref().unwrap().controls[index].tabs
        {
            let container = &self.form.as_ref().unwrap().controls[index];
            Ok(Some(if container.kind == ControlKind::MultiPage {
                Value::Long(strip.selected)
            } else {
                strip.selected_item(index)
            }))
        } else if self.name_key(object).is_some() && arguments.is_empty() {
            self.name_member(object, "value", arguments)
        } else if !arguments.is_empty()
            && let Ok(range) = self.range(object)
        {
            if range.view == RangeView::Areas {
                self.member(object, "item", arguments)
            } else {
                self.range_item(&range, arguments)
            }
        } else {
            Ok(None)
        }
    }

    fn set_default_member(
        &mut self,
        object: ObjectHandle,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if self.calculating_project.is_some() {
            return Err(HostError::new(1004, "Unsupported operation in a worksheet function"));
        }
        if is_form_event_value(object) && arguments.is_empty() {
            return self.set_member(object, "value", arguments, value);
        }
        if self.ranges.opened_workbooks.class(object).is_some() {
            return self.set_added_range(object, if arguments.is_empty() { "value" } else { "item" }, arguments, value);
        }
        if addins::is_caller_object(object) {
            return self.caller.as_mut().ok_or_else(addins::caller_closed)?
                .set_default_member(object, arguments, value);
        }
        #[cfg(windows)]
        if self.ranges.automation.contains(object) {
            return self.ranges.automation.set_member(object, "item", arguments, &value);
        }
        if let Ok(range) = self.range(object)
            && range.view != RangeView::Areas
        {
            let target = if arguments.is_empty() {
                object
            } else if let Some(Value::Object(item)) = self.range_item(&range, arguments)? {
                item
            } else {
                return Err(HostError::new(438, "Range item is unavailable"));
            };
            return self.set_member(target, "value", &[], value);
        }
        Err(HostError::new(438, "Object has no writable indexed default member"))
    }

    fn coerce_member_to_string(&self, object: ObjectHandle, name: &str, value: &Value) -> bool {
        if matches!(name, "text" | "value") && !matches!(value, Value::Null) {
            if let Ok(Some(target)) = self.ranges.program_forms.target(object) {
                return self.ranges.program_forms.is_text_box(target);
            }
            if let Some(index) = self.form_control_index(object) {
                return self.form.as_ref().is_some_and(|form| form.controls[index].kind == ControlKind::TextBox);
            }
        }
        self.member_takes_string(object, name)
    }

    fn member_takes_string(&self, object: ObjectHandle, name: &str) -> bool {
        if self.point_object_type(object) == Some("DataLabel") && matches!(name, "text" | "caption") {
            return true;
        }
        if let Ok(Some(target)) = self.ranges.program_forms.target(object) {
            return self.ranges.program_forms.takes_string(target, name);
        }
        if self.name_key(object).is_some() && matches!(name, "name" | "namelocal") {
            return true;
        }
        if self.ranges.tables.key(object).is_some() && matches!(name, "name" | "displayname") {
            return true;
        }
        if object == FORM_OBJECT {
            return matches!(name, "tag" | "caption");
        }
        self.form_control_index(object).is_some_and(|index| {
            matches!(name, "tag" | "controltiptext")
                || name == "caption" && self.form.as_ref().is_some_and(|f| f.controls[index].kind.exposes_caption())
        })
    }

    fn handles_reference_member_assignment(&self, object: ObjectHandle, name: &str) -> bool {
        #[cfg(windows)]
        if self.ranges.automation.accepts_object_assignment(object, name) {
            return true;
        }
        if name == "picture" && matches!(self.object_type(object), Some("UserForm" | "Image" | "CommandButton" | "Label" | "CheckBox" | "ToggleButton" | "OptionButton")) {
            return true;
        }
        if name == "iconset" && self.object_type(object) == Some("IconSetCondition") {
            return true;
        }
        name == "activecontrol"
            && matches!(self.object_type(object), Some("UserForm" | "Frame" | "Page"))
    }

    fn set_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if self.calculating_project.is_some() {
            return Err(HostError::new(1004, "Unsupported operation in a worksheet function"));
        }
        if file_dialog::FileDialogs::object_type(object).is_some() {
            return self.set_file_dialog_member(object, name, arguments, value);
        }
        if self.set_characters_member(object, name, arguments, &value)? {
            return Ok(());
        }
        if let Some(owner) = self.form_font_owner(object) {
            let target = owner.font_mut(self.form.as_deref_mut().expect("font parent form"));
            let mut font = target.clone().unwrap_or_default();
            font.set_member(name, arguments, value)?;
            *target = Some(font);
            return Ok(());
        }
        if self.ranges.opened_workbooks.class(object).is_some() {
            return self.set_added_range(object, name, arguments, value);
        }
        if let Some(sort) = self.ranges.sorts.find(object) {
            return self.set_sort_member(sort, name, arguments, value);
        }
        if addins::is_caller_object(object) {
            return self.caller.as_mut().ok_or_else(addins::caller_closed)?
                .set_member(object, name, arguments, value);
        }
        if let Some((worksheet, position)) = self.header_footer_picture_object(object) {
            return self.set_header_footer_picture_member(worksheet, position, name, arguments, value);
        }
        if let Some(index) = document_properties::builtin_index(object) {
            return self.set_builtin_property(index, name, arguments, value);
        }
        if let Some(index) = document_properties::property_index(object) {
            return self.set_custom_property(index, name, arguments, value);
        }
        if let Some(index) = addins::index(object) {
            return self.set_addin_member(index, name, arguments, value);
        }
        if let Some(target) = self.ranges.program_forms.target(object)? {
            return self.with_program_form(target.instance, |host| host.set_member(target.local, name, arguments, value));
        }
        if object == WINDOW_OBJECT {
            return self.set_window_member(name, arguments, value);
        }
        if let Some(pivot) = self.ranges.pivots.get(object).cloned() {
            return self.set_pivot_member(pivot, name, arguments, value);
        }
        if let Some(range) = self.hyperlink_range(object) {
            return self.set_hyperlink_member(range, name, arguments, value);
        }
        if let Some(shape) = self.ranges.shapes.get(object) {
            return self.set_shape_member(shape, name, arguments, value);
        }
        if let Some(worksheet) = self.outline_worksheet(object) {
            return self.set_outline_member(worksheet, name, arguments, &value);
        }
        if object == WORKBOOK_OBJECT && name == "saved" {
            if !arguments.is_empty() {
                return Err(HostError::new(450, "Workbook.Saved takes no arguments"));
            }
            let saved = address_flag(Some(&value), false)?;
            self.saved_override = Some((self.commands.len(), saved));
            return Ok(());
        }
        if object == WORKBOOK_OBJECT && name == "precisionasdisplayed" && arguments.is_empty() {
            let full_precision = !address_flag(Some(&value), false)?;
            return self.execute_recalculating(SheetCommand::SetFullPrecision { full_precision });
        }
        if object == WORKBOOK_OBJECT && name == "date1904" && arguments.is_empty() {
            let date1904 = address_flag(Some(&value), false)?;
            if self
                .staged
                .presentation()
                .workbook
                .as_ref()
                .is_some_and(|book| book.date1904 != date1904)
            {
                return self.execute_recalculating(SheetCommand::SetDate1904 { date1904 });
            }
            return Ok(());
        }
        if find_format::object_type(object).is_some() {
            return self.set_cell_format_member(object, name, arguments, value);
        }
        if program_forms::is_return_boolean(object) && name == "value" && arguments.is_empty() {
            let state = self.ranges.program_forms.return_boolean(object)?;
            *state = boolean_control_value(value)?
                .ok_or_else(|| HostError::new(94, "Invalid use of Null"))?;
            return Ok(());
        }
        if form_viewport::is_return_single(object) && name == "value" && arguments.is_empty() {
            *self.return_single(object)? = form_point(value, false)? as f32;
            return Ok(());
        }
        if is_return_integer(object) && name == "value" && arguments.is_empty() {
            let code = self
                .form
                .as_mut()
                .and_then(|form| form.return_integer.as_mut())
                .filter(|(handle, _)| *handle == object)
                .map(|(_, code)| code)
                .or_else(|| self.ranges.program_forms.key_argument_mut(object))
                .ok_or_else(|| {
                    HostError::new(91, "The form event argument is no longer available")
                })?;
            *code = value
                .into_integer()
                .map_err(|(number, message)| HostError::new(number, message))?;
            return Ok(());
        }
        if self.name_key(object).is_some() {
            return self.set_name_member(object, name, arguments, value);
        }
        if let Some(part) = self.ranges.tables.parts.part(object) {
            return self.set_list_part_member(part, name, arguments, value);
        }
        if self.ranges.tables.key(object).is_some() {
            return self.set_list_object_member(object, name, arguments, value);
        }
        if self.chart_type(object).is_some() {
            return self.set_chart_member(object, name, arguments, value);
        }
        if let Some(condition) = ConditionObject::decode(object) {
            return self.set_condition_member(condition, name, arguments, value);
        }
        if range_format::display_format_range(object).is_some() {
            return Err(HostError::new(438, "DisplayFormat is read-only"));
        }
        if let Some((kind, range, display)) = RangeFormat::from_object(object) {
            if display {
                return Err(HostError::new(438, "DisplayFormat is read-only"));
            }
            return self.set_range_format_member(kind, range, name, arguments, value);
        }
        if let Some(borders) = Borders::from_object(object) {
            if borders.display {
                return Err(HostError::new(438, "DisplayFormat is read-only"));
            }
            return self.set_border_member(borders, name, arguments, value);
        }
        if let Some(range) = validation::from_object(object) {
            return self.set_validation_member(range, name, arguments, value);
        }
        if self.ranges.edit_ranges.contains(object) {
            return self.set_edit_range_member(object, name, arguments, value);
        }
        if self.worksheet_from_protection(object).is_some() || self.edit_ranges_sheet(object).is_some() {
            return Err(HostError::new(438, "Worksheet Protection options are read-only"));
        }
        if let Some(worksheet) = self.worksheet_tab_sheet(object) {
            return self.set_worksheet_tab_member(worksheet, name, arguments, value);
        }
        if let Some(worksheet) = self.page_setup_worksheet(object) {
            return self.set_page_setup_member(worksheet, name, arguments, value);
        }
        if let Some(page) = self.print_page_object(object) {
            return self.set_print_page_member(page, name, arguments, value);
        }
        #[cfg(windows)]
        if self.ranges.automation.contains(object) {
            return self
                .ranges
                .automation
                .set_member(object, name, arguments, &value);
        }
        if object == FORM_OBJECT || self.form_control_index(object).is_some() {
            return self.set_form_member(object, name, arguments, value);
        }
        if let Some((strip, tab)) = tab_strip::tab(object) {
            return self.set_tab_member(strip, tab, name, arguments, value);
        }
        if let Some(sheet) = self.bound_worksheet(object)
            && name == "visible"
        {
            return self.set_worksheet_visibility(sheet, arguments, &value);
        }
        if let Some(sheet) = self.bound_worksheet(object)
            && name == "enableselection"
        {
            return self.set_enable_selection(sheet, arguments, value);
        }
        if let Some(sheet) = self.bound_worksheet(object)
            && name == "autofiltermode"
        {
            if !arguments.is_empty() {
                return Err(HostError::new(
                    450,
                    "Worksheet.AutoFilterMode takes no arguments",
                ));
            }
            return self.set_auto_filter_mode(sheet, &value);
        }
        if let Some(sheet) = self.bound_worksheet(object)
            && name == "standardwidth"
        {
            if !arguments.is_empty() {
                return Err(HostError::new(
                    450,
                    "Worksheet.StandardWidth takes no arguments",
                ));
            }
            return self.set_standard_width(sheet, &value);
        }
        if let Some(sheet) = self.bound_worksheet(object)
            && name == "name"
        {
            if !arguments.is_empty() {
                return Err(HostError::new(450, "Worksheet.Name takes no arguments"));
            }
            let name = match value {
                Value::Text(name) => name,
                Value::Empty => String::new(),
                Value::Null => return Err(HostError::new(94, "Invalid use of Null")),
                Value::Utf16(_) | Value::ByteString(_) => {
                    return Err(HostError::new(
                        1004,
                        "Worksheet.Name requires valid Unicode",
                    ));
                }
                _ => return Err(HostError::new(13, "Worksheet.Name requires a string")),
            };
            return self.execute_recalculating(SheetCommand::RenameSheet { sheet, name });
        }
        if let Some(sheet) = self.bound_worksheet(object)
            && matches!(name, "range" | "cells")
        {
            if let Some(Value::Object(range)) = self.worksheet_member(sheet, name, arguments)? {
                return self.set_member(range, "value", &[], value);
            }
            return Err(HostError::new(438, "Worksheet range is unavailable"));
        }
        if object == APPLICATION_OBJECT {
            if name == "statusbar" && arguments.is_empty() {
                if let Some(caller) = &mut self.caller {
                    return caller.host.set_member(object, name, arguments, value);
                }
                return self.ranges.status_bar.set(value);
            }
            if international::is_separator_setting(name) {
                if let Some(caller) = &mut self.caller {
                    return caller.host.set_member(object, name, arguments, value);
                }
                return self.ranges.number_separators.set(name, arguments, value);
            }
            if let Some(caller) = &mut self.caller
                && matches!(name, "enableevents" | "displayalerts")
                && arguments.is_empty()
            {
                caller.host.set_member(object, name, arguments, value.clone())?;
            }
            if name == "cutcopymode" && arguments.is_empty() {
                if !address_flag(Some(&value), false)? {
                    self.clipboard = None;
                    return Ok(());
                }
                return Err(HostError::new(1004, "Start copy mode with Range.Copy"));
            }
            if name == "calculatebeforesave" && arguments.is_empty() {
                let calc_on_save = address_flag(Some(&value), false)?;
                return self.execute_recalculating(SheetCommand::SetCalculationOnSave { calc_on_save });
            }
            if arguments.is_empty() && matches!(name, "iteration" | "maxiterations" | "maxchange") {
                let book = self.staged.presentation().workbook.as_deref()
                    .ok_or_else(|| HostError::new(1004, "The calculation workbook is unavailable"))?;
                let (mut iterate, mut max_iterations, mut max_change) =
                    (book.iterate, book.max_iterations, book.max_change);
                match name {
                    "iteration" => iterate = address_flag(Some(&value), false)?,
                    "maxiterations" => {
                        let count = range_geometry_argument(Some(&value))?.unwrap_or(0);
                        if !(1..=32_767).contains(&count) {
                            return Err(HostError::new(1004, "MaxIterations must be between 1 and 32767"));
                        }
                        max_iterations = count as u32;
                    }
                    _ => {
                        let change = match &value {
                            Value::Empty => Some(0.0),
                            Value::Text(text) => text.trim().parse().ok(),
                            Value::Null => return Err(HostError::new(94, "Invalid use of Null")),
                            _ => value.worksheet_number(),
                        }.ok_or_else(|| HostError::new(13, "MaxChange requires a number"))?;
                        if !change.is_finite() || change < 0.0 {
                            return Err(HostError::new(1004, "MaxChange must be a nonnegative finite number"));
                        }
                        max_change = change.into();
                    }
                }
                return self.execute_recalculating(SheetCommand::SetIterativeCalculation {
                    iterate,
                    max_iterations,
                    max_change,
                });
            }
            if name == "calculation" && arguments.is_empty() {
                let mode = range_geometry_argument(Some(&value))
                    .map_err(|error| HostError::new(error.number, "Invalid calculation mode"))?;
                let mode = match mode {
                    Some(mode) if mode == i64::from(XL_CALC_AUTOMATIC) => CalcMode::Auto,
                    Some(mode) if mode == i64::from(XL_CALC_MANUAL) => CalcMode::Manual,
                    Some(mode) if mode == i64::from(XL_CALC_SEMIAUTOMATIC) => CalcMode::AutoNoTable,
                    _ => return Err(HostError::new(1004, "Invalid calculation mode")),
                };
                return self.execute_recalculating(SheetCommand::SetCalculationMode { mode });
            }
            if self.ranges.environment.set(name, arguments, value.clone())? {
                return Ok(());
            }
            let (setting, label) = match (name, arguments) {
                ("enableevents", []) => (&mut *self.events_enabled, "EnableEvents"),
                ("displayalerts", []) => (&mut self.display_alerts, "DisplayAlerts"),
                _ => {
                    return Err(HostError::new(
                        438,
                        "Application property unavailable for assignment",
                    ));
                }
            };
            *setting = match value {
                Value::Boolean(value) => value,
                Value::Byte(value) => value != 0,
                Value::Integer(value) => value != 0,
                Value::Long(value) => value != 0,
                Value::LongLong(value) => value != 0,
                Value::Single(value) => value != 0.,
                Value::Double(value) => value != 0.,
                _ => {
                    return Err(HostError::new(
                        13,
                        format!("Application.{label} requires a Boolean value"),
                    ));
                }
            };
            return Ok(());
        }
        if name == "name" {
            let range = self.range(object)?;
            if range.view != RangeView::Areas {
                return self.set_range_name(&range, arguments, value);
            }
        }
        if matches!(name, "range" | "item" | "cells") {
            let range = self.range(object)?;
            if range.view == RangeView::Areas {
                return Err(HostError::new(438, "Areas properties cannot be assigned"));
            }
            if let Some(Value::Object(target)) = self.member(object, name, arguments)? {
                return self.set_member(target, "value", &[], value);
            }
            return Err(HostError::new(438, "Relative range is unavailable"));
        }
        let canonical_name = formula_local::canonical_member(name);
        let name = canonical_name.unwrap_or(name);
        if name == "value" {
            range_value_arguments(arguments)?;
        } else if !matches!(
            name,
            "value2"
                | "formula"
                | "formula2"
                | "formulaarray"
                | "formular1c1"
                | "formula2r1c1"
                | "numberformat"
                | "numberformatlocal"
                | "horizontalalignment"
                | "verticalalignment"
                | "wraptext"
                | "shrinktofit"
                | "indentlevel"
                | "orientation"
                | "locked"
                | "formulahidden"
                | "hidden"
                | "outlinelevel"
                | "showdetail"
                | "rowheight"
                | "columnwidth"
                | "usestandardheight"
                | "usestandardwidth"
                | "pagebreak"
                | "mergecells"
        ) || !arguments.is_empty()
        {
            return Err(HostError::new(
                438,
                "Cell property is unavailable for assignment",
            ));
        }
        let range = self.range(object)?;
        if range.view == RangeView::Areas {
            return Err(HostError::new(438, "Areas properties cannot be assigned"));
        }
        if let Some(property) = RangeStyleProperty::from_member(name) {
            return self.set_range_style_property(&range, property, &value);
        }
        if matches!(name, "rowheight" | "columnwidth" | "usestandardheight" | "usestandardwidth") {
            let axis = if matches!(name, "rowheight" | "usestandardheight") {
                Axis::Rows
            } else {
                Axis::Columns
            };
            if matches!(name, "usestandardheight" | "usestandardwidth") {
                if address_flag(Some(&value), false)? {
                    self.reset_axis_size(&range, axis)?;
                }
                return Ok(());
            }
            return self.set_axis_size(&range, axis, &value);
        }
        if name == "hidden" {
            let hidden = address_flag(Some(&value), false)?;
            return self.set_axis_visibility(&range, hidden);
        }
        if name == "outlinelevel" {
            return self.set_outline_level(&range, &value);
        }
        if name == "showdetail" {
            let show = address_flag(Some(&value), false)?;
            return self.outline_detail(&range, Some(show)).map(|_| ());
        }
        if name == "pagebreak" {
            return self.set_manual_page_break(&range, &value);
        }
        if name == "mergecells" {
            return if address_flag(Some(&value), false)? {
                self.merge_cells(range.worksheet, &range.areas, false)
            } else {
                self.unmerge_cells(range.worksheet, &range.areas)
            };
        }
        if matches!(name, "locked" | "formulahidden") {
            if self.sheet(range.worksheet)?.protection.is_some() {
                return Err(HostError::new(
                    1004,
                    "Cell protection cannot be changed on a protected worksheet",
                ));
            }
            let flag = address_flag(Some(&value), false)?;
            let change = if name == "locked" {
                StyleChange::Locked(flag)
            } else {
                StyleChange::FormulaHidden(flag)
            };
            return self.apply_range_format(&range, Some(change));
        }
        if matches!(name, "numberformat" | "numberformatlocal") {
            let Value::Text(format) = value else {
                return Err(HostError::new(
                    13,
                    "Range.NumberFormat requires a format string",
                ));
            };
            let format = if name == "numberformatlocal" {
                number_format_local::invariant(self, &format)
            } else {
                format
            };
            return self.set_number_format(&range, format);
        }
        let date1904 = self
            .staged
            .presentation()
            .workbook
            .as_ref()
            .is_some_and(|book| book.date1904);
        let name = if name == "formulaarray" {
            if let Value::Text(source) = &value
                && let ibis_calc::input::Typed::Formula(formula) =
                    ibis_calc::input::parse_input(source, date1904)
            {
                return self.set_legacy_array_formula(&range, formula, source.encode_utf16().count());
            }
            // A literal or a Variant array fills ordinary cells, without a CSE group.
            "formula"
        } else {
            name
        };
        let separators = canonical_name.map(|_| formula_local::Separators::for_host(self));
        let numbers = self.ranges.number_separators.input(self);
        if let Value::Array(array) = value {
            let (row_base, column_base) = match *array.bounds() {
                [(column_base, _)] => (None, column_base),
                [(row_base, _), (column_base, _)] => (Some(row_base), column_base),
                _ => {
                    return Err(HostError::new(
                        1004,
                        "Expected a one- or two-dimensional array",
                    ));
                }
            };
            return self.write_range(range.worksheet, &range.areas, |area, row, column, format| {
                let value = column_base
                    .checked_add((column - area.first_column) as i32)
                    .and_then(|column| match row_base {
                        Some(base) => base
                            .checked_add((row - area.first_row) as i32)
                            .and_then(|row| array.value_at(&[row, column])),
                        None => array.value_at(&[column]),
                    });
                let value = value.unwrap_or(Value::Error(2042));
                if matches!(name, "value" | "value2")
                    && let Value::Text(text) = &value
                {
                    return range_value_text_for_format(text, format, || {
                        parse_range_value_text(text, date1904, 7, numbers)
                    });
                }
                let value = formula_local::Separators::canonicalize(separators, value, r1c1_formula_property(name));
                let input = cell_input(value, name, date1904, (row, column))?;
                Ok((input, None))
            });
        }
        if matches!(name, "value" | "value2")
            && let Value::Text(text) = &value
        {
            let parsed = parse_range_value_text(text, date1904, 1004, numbers);
            return self.write_range(range.worksheet, &range.areas, |_, _, _, format| {
                range_value_text_for_format(text, format, || parsed.clone())
            });
        }
        let value = formula_local::Separators::canonicalize(separators, value, r1c1_formula_property(name));
        if r1c1_formula_property(name) {
            return self.write_range(range.worksheet, &range.areas, |_, row, column, _| {
                let input = cell_input(value.clone(), name, date1904, (row, column))?;
                Ok((input, None))
            });
        }
        let input = cell_input(value, name, date1904, (0, 0))?;
        self.write_range(range.worksheet, &range.areas, |_, _, _, _| {
            Ok((input.clone(), None))
        })
    }
}

#[cfg(test)]
mod tests {
    use super::{WorkbookMacro, WorkbookMacroError, run_workbook_macro};
    use ibis_doc_model::{CalcMode, CellValue, Document, sheet_calc::sheet_of_slide};
    use ibis_formats::{Kind, blank};

    #[test]
    fn vba_status_bar_shares_text_per_workbook_and_false_resets_it() {
        let mut document = Document::new(blank(Kind::Workbook));
        let baseline = document.presentation().clone();
        let sheet = baseline.slides[0].id;
        let source = r#"
Sub ReadStatus()
    Debug.Print TypeName(Application.StatusBar), Application.StatusBar
End Sub
Sub SetStatus()
    Application.StatusBar = "処理しています"
End Sub
Sub CheckedStatus()
    On Error Resume Next
    Application.StatusBar = Null
    Debug.Print Err.Number
    Application.StatusBar = ChrW(&HD800)
    Debug.Print AscW(Application.StatusBar)
End Sub
Sub ResetStatus()
    Application.StatusBar = False
End Sub
"#;
        let mut first = WorkbookMacro::load(source).unwrap();
        let mut second = WorkbookMacro::load(source).unwrap();
        let mut isolated = WorkbookMacro::load(source).unwrap();
        let status_bar = super::VbaStatusBar::default();
        first.share_status_bar(status_bar.clone());
        second.share_status_bar(status_bar.clone());
        assert_eq!(first.invoke(&mut document, sheet, "ReadStatus", &[]).unwrap().immediate_output, ["Boolean\tFalse"]);
        first.invoke(&mut document, sheet, "SetStatus", &[]).unwrap();
        assert_eq!(second.invoke(&mut document, sheet, "ReadStatus", &[]).unwrap().immediate_output, ["String\t処理しています"]);
        assert_eq!(isolated.invoke(&mut document, sheet, "ReadStatus", &[]).unwrap().immediate_output, ["Boolean\tFalse"]);
        assert_eq!(second.invoke(&mut document, sheet, "CheckedStatus", &[]).unwrap().immediate_output, ["94", "-10240"]);
        assert_eq!(status_bar.text().as_deref(), Some("�"));
        second.invoke(&mut document, sheet, "ResetStatus", &[]).unwrap();
        assert_eq!(first.invoke(&mut document, sheet, "ReadStatus", &[]).unwrap().immediate_output, ["Boolean\tFalse"]);
        assert_eq!(status_bar.text(), None);
        assert_eq!(*document.presentation(), baseline);
    }

    #[test]
    fn vba_get_object_binds_the_loaded_workbook_and_application() {
        let directory = tempfile::tempdir().unwrap();
        let path = directory.path().join("Customer.xlsm");
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        document.set_file(Some(path.to_string_lossy().into_owned()));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(&mut document, worksheet, r#"
Sub BindObjects()
    Dim book As Object, instance As Object
    Set instance = VBA.Interaction.GetObject(Class:="Excel.Application")
    Set book = GetObject(Class:="Excel.SheetMacroEnabled.12", PathName:=ThisWorkbook.FullName)
    Debug.Print instance Is Application, book Is ThisWorkbook
    Range("A1").Value2 = 15
    Debug.Print book.Worksheets(1).Range("A1").Value2
    On Error Resume Next
    Set book = GetObject("Another.xlsm")
    Debug.Print Err.Number, book Is ThisWorkbook
    Err.Clear
    Set instance = GetObject(Class:="Unavailable.TestClass")
    Debug.Print Err.Number, instance Is Application
End Sub
"#, "BindObjects", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True\tTrue", "15", "432\tTrue", "429\tTrue"]);
    }

    #[test]
    fn vba_moves_form_controls_and_dispatches_parent_layout() {
        use super::{ControlKind, FormTab, FormTabStrip, RuntimeControl, RuntimeForm};
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let control = |name: &str, parent, kind| RuntimeControl {
            state: super::FormControlState::DesignTime,
            parent,
            kind,
            name: name.into(),
            caption: String::new(),
            value: String::new(),
            group: String::new(),
            tag: String::new(),
            tooltip: String::new(),
            triple_state: false,
            editing: Default::default(),
            tab_index: -1,
            tab_stop: false,
            list: None,
            picture: None,
            tabs: None,
            left: 4.,
            top: 8.,
            width: 20.,
            height: 30.,
            enabled: true,
            visible: true,
        };
        let mut multi_page = control("MultiPage1", None, ControlKind::MultiPage);
        multi_page.tabs = Some(FormTabStrip {
            items: vec![FormTab {
                id: 27,
                created_at_runtime: false,
                name: "Page1".into(),
                caption: "Page".into(),
                tooltip: String::new(),
                tag: String::new(),
                accelerator: String::new(),
                page: Some(6),
                transition_effect: 0,
                transition_period: 0,
                enabled: true,
                visible: true,
            }],
            next_id: 28,
            selected: 0,
            orientation: 0,
            multi_row: false,
            style: 0,
            fixed_width: 0.,
            fixed_height: 0.,
        });
        let mut form = RuntimeForm {
            font: None,
            tag: String::new(),
            name: "Probe".into(),
            caption: "Probe".into(),
            width: 200.,
            height: 100.,
            close_requested: false,
            visibility: Default::default(),
            abrupt_end: false,
            return_integer: None,
            focus: Default::default(),
            controls: vec![
                control("Frame1", None, ControlKind::Frame),
                control("Label1", Some(0), ControlKind::Label),
                control("Label2", Some(0), ControlKind::Label),
                control("Input1", Some(0), ControlKind::TextBox),
                control("Input2", Some(0), ControlKind::TextBox),
                multi_page,
                control("Page1", Some(5), ControlKind::Page),
                control("PageText", Some(6), ControlKind::TextBox),
            ],
        };
        let mut macro_ = WorkbookMacro::load(
            r#"
Sub Run()
    Label1.Move Width:=45, Left:=-3.5, Layout:=True
    Frame1.Controls.Move Y:=1.5, X:=4
    Frame1.Move , 24, , 50, True
    Dim child As MSForms.Control
    For Each child In Frame1.Controls
        If TypeOf child Is MSForms.Label And TypeOf child Is MSForms.Control Then Debug.Print child.Name
    Next
    On Error Resume Next
    Label1.Move Left:=100, Width:=-1
    Debug.Print Err.Number, Label1.Left, Label1.Top, Label1.Width
    Err.Clear
    Frame1.Controls.Move Y:=2
    Debug.Print Err.Number, Label2.Left, Label2.Top
    Err.Clear
    Set child = Me
    Debug.Print Err.Number
End Sub
Sub Tabs()
    Input1.TabIndex = 0
    Input2.TabIndex = 1
    Input2.TabStop = True
    Input2.TabIndex = 0
    Debug.Print VarType(Input1.TabIndex), Input1.TabIndex, Input2.TabIndex, Input2.TabStop, Frame1.TabIndex
    Input2.TabIndex = 1234
    Debug.Print Input2.TabIndex, Input1.TabIndex
    On Error Resume Next
    Input2.TabIndex = -1
    Debug.Print Err.Number, Input2.TabIndex
End Sub
Sub TestCycle()
    Debug.Print Me.Cycle, Frame1.Cycle, MultiPage1.Pages(0).Cycle
    Me.Cycle = MSForms.fmCycleCurrentForm
    Frame1.Cycle = 1.1
    MultiPage1.Pages(0).Cycle = fmCycleCurrentForm
    Debug.Print Me.Cycle, Frame1.Cycle, MultiPage1.Pages(0).Cycle
    On Error Resume Next
    Frame1.Cycle = 1
    Debug.Print Err.Number, Frame1.Cycle
    Err.Clear
    Frame1.Cycle = fmCycleAllForms
    Debug.Print Frame1.Cycle
End Sub
Sub Align()
    Debug.Print Label1.TextAlign, Input1.TextAlign
    Label1.TextAlign = fmTextAlignCenter
    Input1.TextAlign = fmTextAlignRight
    Dim combo As MSForms.ComboBox
    Set combo = Me.Controls.Add("Forms.ComboBox.1", "AlignmentProbe")
    combo.TextAlign = fmTextAlignCenter
    Debug.Print combo.TextAlign
    Me.Controls.Remove "AlignmentProbe"
    On Error Resume Next
    Label1.TextAlign = 4
    Debug.Print Err.Number, Label1.TextAlign, Input1.TextAlign
End Sub
Sub InspectControls(ByVal wideIndex As Variant)
    Dim children As Object
    Dim smallIndex As Byte
    Set children = Frame1.Controls
    smallIndex = 0
    Debug.Print children.Item(CollectionIndex:=smallIndex).Name
    Debug.Print children(CollectionIndex:="label2").Name
    Debug.Print Frame1.Controls(CollectionIndex:=wideIndex).Name
    On Error Resume Next
    Debug.Print children.Item(CollectionIndex:=-1).Name
    Debug.Print Err.Number
    Err.Clear
    Debug.Print children.Item(CollectionIndex:=1.25).Name
    Debug.Print Err.Number
    Err.Clear
    Debug.Print children.Item(CollectionIndex:="missing").Name
    Debug.Print Err.Number
End Sub
Sub GetParents()
    Dim owner As Object
    Dim page As Object
    Set owner = Frame1.Controls.Parent
    Debug.Print owner Is Frame1
    Debug.Print Label1.Parent.Name, Frame1.Parent.Name
    Debug.Print Me.Controls.Parent Is Me
    Set page = MultiPage1.Pages.Item(0)
    Set owner = page.Controls.Item(0).Parent
    Debug.Print owner Is page
    Debug.Print page.Controls.Parent Is page
    Debug.Print page.Parent Is MultiPage1
    Debug.Print MultiPage1.Pages.Parent Is MultiPage1
    owner.Caption = "Renamed page"
    Debug.Print page.Caption
    owner.ControlTipText = "Page details"
    Debug.Print page.ControlTipText
End Sub
Sub InspectPages(ByVal wideIndex As Variant)
    Dim pages As Object
    Dim page As Object
    Dim inserted As Object
    Dim smallIndex As Byte
    Set pages = MultiPage1.Pages
    smallIndex = 0
    Set page = pages.Item(CollectionIndex:=smallIndex)
    Set inserted = pages.Add(Name:="NewPage", Index:=0)
    Debug.Print page.Name, page.Index
    Debug.Print pages(CollectionIndex:=wideIndex) Is page
    Debug.Print MultiPage1.Pages(CollectionIndex:="newpage") Is inserted
    Debug.Print pages.SelectedItem Is page
    On Error Resume Next
    Debug.Print pages.Item(CollectionIndex:=-1).Name
    Debug.Print Err.Number
    Err.Clear
    Debug.Print pages.Item(CollectionIndex:=0.75).Name
    Debug.Print Err.Number
    Err.Clear
    Debug.Print pages.Item().Name
    Debug.Print Err.Number
    Err.Clear
    Debug.Print pages.Item(Index:=0, CollectionIndex:=0).Name
    Debug.Print Err.Number
    Err.Clear
    Debug.Print pages.Item(Unknown:=0).Name
    Debug.Print Err.Number
    Err.Clear
    pages.Remove CollectionIndex:="newpage"
    Debug.Print pages.Item(CollectionIndex:="page1") Is page
    Debug.Print inserted.Name
    Debug.Print Err.Number
End Sub
Sub AddControls()
    Dim added As MSForms.Label
    Dim owner As MSForms.Frame
    Dim page As MSForms.Page
    Dim button As MSForms.CommandButton
    Set added = Me.Controls.Add(ProgID:="mSforms.Label.1", Visible:=False)
    Debug.Print added.Name, added.Tag, added.Visible, TypeOf added Is MSForms.Label
    Set added = Frame1.Controls.Add(Name:="Inner", ProgID:="Forms.Label.1")
    Debug.Print added.Parent Is Frame1
    Set page = MultiPage1.Pages(0)
    Set added = page.Controls.Add("Forms.Label.1", "StatusLine")
    Debug.Print added.Parent Is page
    Set owner = Me.Controls.Add("Forms.Frame.1", "Box")
    Set added = owner.Controls.Add("Forms.Label.1", "BoxLabel")
    Debug.Print owner.Parent Is Me, added.Parent Is owner, owner.Controls.Count
    Set button = Me.Controls.Add("MSForms.CommandButton.1")
    button.Caption = "Continue"
    Debug.Print button.Name, button.Caption, button.TabStop, button.TabIndex
    button.Name = "ConfirmOrder"
    Debug.Print Me.Controls("confirmorder") Is button, button.Caption
    Debug.Print Me!ConfirmOrder Is button, Me![ConfirmOrder].Name
    With Me
        !ConfirmOrder.Caption = "Confirmed"
    End With
    Debug.Print Me!ConfirmOrder.Caption
    On Error Resume Next
    Debug.Print Me.Controls("CommandButton1").Name
    Debug.Print Err.Number
    Err.Clear
    button.Name = "Inner"
    Debug.Print Err.Number, button.Name
    Err.Clear
    Frame1.Name = "RenamedFrame"
    Debug.Print Err.Number, Frame1.Name
    Err.Clear
    Me.Controls.Remove CollectionIndex:="Frame1"
    Debug.Print Err.Number, Frame1.Name
    Err.Clear
    Me.Controls.Add "Forms.Label.1", "inner"
    Debug.Print Err.Number
    Err.Clear
    Me.Controls.Add "Forms.Label.1", "If"
    Debug.Print Err.Number
    Err.Clear
    Me.Controls.Add "Unapproved.Component.1", "NeverAdded"
    Debug.Print Err.Number
    Err.Clear
    Me.Controls.Clear
    Debug.Print Err.Number
    Debug.Print Me.Controls.Count, Frame1.Controls.Count, page.Controls.Count
End Sub
Sub ScrollContainers()
    Me.ScrollBars = fmScrollBarsBoth
    Me.KeepScrollBarsVisible = fmScrollBarsVertical
    Me.ScrollWidth = Me.Width + 40
    Me.ScrollLeft = 100
    Me.ScrollHeight = Me.Height + 30
    Me.ScrollTop = 12.5
    Frame1.ScrollBars = fmScrollBarsHorizontal
    Frame1.ScrollWidth = Frame1.Width + 15
    Frame1.ScrollLeft = 5
    With MultiPage1.Pages(0)
        .ScrollBars = fmScrollBarsVertical
        .ScrollHeight = MultiPage1.Height + 25
        .ScrollTop = 50
    End With
    Debug.Print Me.ScrollBars, Me.KeepScrollBarsVisible, Me.ScrollLeft, Me.ScrollTop
    Debug.Print Frame1.ScrollLeft, MultiPage1.Pages(0).ScrollTop
    On Error Resume Next
    Me.ScrollHeight = -1
    Debug.Print Err.Number, Me.ScrollTop
    Err.Clear
    Me.ScrollBars = 4
    Debug.Print Err.Number, Me.ScrollBars
    Me.ScrollWidth = 0
    Debug.Print Me.ScrollLeft, Me.ScrollWidth = Me.Width
    On Error GoTo 0
    Me.Scroll ActionY:=fmScrollActionEnd
    Debug.Print Me.ScrollTop
    MultiPage1.Pages(0).Scroll , fmScrollActionBegin
    Debug.Print MultiPage1.Pages(0).ScrollTop
    Frame1.Scroll ActionX:=fmScrollActionEnd
    Debug.Print Frame1.ScrollLeft
    On Error Resume Next
    Me.Scroll 0, 7
    Debug.Print Err.Number, Me.ScrollTop
End Sub
Private Sub Frame1_Scroll(ByVal ActionX As MSForms.fmScrollAction, ByVal ActionY As MSForms.fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As MSForms.ReturnSingle, ByVal ActualDy As MSForms.ReturnSingle)
    If ActionX = fmScrollActionPropertyChange Then Exit Sub
    Debug.Print ActionX, RequestDx, CSng(ActualDx)
    ActualDx = 0
End Sub
Private Sub MultiPage1_Scroll(ByVal Index As Long, ByVal ActionX As MSForms.fmScrollAction, ByVal ActionY As MSForms.fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As MSForms.ReturnSingle, ByVal ActualDy As MSForms.ReturnSingle)
    If ActionY = fmScrollActionPropertyChange Then Exit Sub
    Debug.Print Index, ActionY, CSng(ActualDy)
    ActualDy = -5
End Sub
Sub FocusControls()
    Input1.SetFocus
    On Error Resume Next
    Input2.Enabled = False
    Input2.SetFocus
    Debug.Print Err.Number
    Err.Clear
    Input1.SetFocus 1
    Debug.Print Err.Number
End Sub
Sub EnterFieldBehaviorProbe()
    Debug.Print Input1.EnterFieldBehavior
    Input1.EnterFieldBehavior = MSForms.fmEnterFieldBehaviorRecallSelection
    On Error Resume Next
    Input1.EnterFieldBehavior = 2
    Debug.Print Err.Number, Input1.EnterFieldBehavior
    Input1.SetFocus
End Sub
Sub HideRequestedFocus()
    Input1.SetFocus
    Frame1.Visible = False
End Sub
Sub FocusFrame()
    Frame1.SetFocus
End Sub
Sub FocusFirstChild()
    Input2.Enabled = True
    Input2.TabIndex = 0
    Frame1.SetFocus
End Sub
Sub FocusEmptyFrame()
    Dim emptyFrame As MSForms.Frame
    Set emptyFrame = Me.Controls.Add("Forms.Frame.1", "EmptyFocusFrame")
    emptyFrame.SetFocus
End Sub
Sub QueryNoActiveControl()
    Debug.Print Me.ActiveControl Is Nothing, Frame1.ActiveControl Is Nothing
End Sub
Sub QueryActiveFrame()
    Dim focused As MSForms.Control
    Set focused = ActiveControl
    Debug.Print focused.Name, Frame1.ActiveControl.Name
End Sub
Sub QueryActivePage()
    PageText.SetFocus
    Debug.Print Me.ActiveControl.Name, PageText.Parent.ActiveControl Is PageText
    Debug.Print Frame1.ActiveControl Is Nothing
    On Error Resume Next
    Set Me.ActiveControl = Input1
    Debug.Print Err.Number, Me.ActiveControl.Name
    Err.Clear
    Set PageText.Parent.ActiveControl = Input1
    Debug.Print Err.Number
    Err.Clear
    Set Me.Caption = Input1
    Debug.Print Err.Number, Me.Caption
End Sub
Private Sub UserForm_AddControl(ByVal item As MSForms.Control)
    Debug.Print "root", item.Name, item.Parent Is Me
    item.Tag = "initialized"
End Sub
Private Sub Frame1_AddControl()
    Debug.Print "frame", Frame1.Controls("Inner").Name
End Sub
Private Sub MultiPage1_AddControl(ByVal position As Long, ByVal item As MSForms.Control)
    Debug.Print "page", position, item.Name
End Sub
Private Sub Frame1_Layout()
    Debug.Print "frame", Label1.Left, Label1.Width
End Sub
Private Sub UserForm_Layout()
    Debug.Print "form", Frame1.Top, Frame1.Height
End Sub
"#,
        )
        .unwrap();
        let scroll = macro_.invoke_form(&mut document, worksheet, "ScrollContainers", &mut form, &mut true).unwrap();
        assert_eq!(scroll.immediate_output, ["3\t2\t40\t12.5", "5\t25", "380\t12.5", "380\t3", "0\tTrue", "30", "0\t5\t-25", "20", "6\t10\t10", "5", "380\t30"]);
        let mut runtime = super::WorkbookEventRuntime::for_runner(&macro_);
        let output = runtime.dispatch(
            &mut document, worksheet,
            super::WorkbookExecution::PreviewViewport {
                runner: &mut macro_, form: &mut form,
                action: crate::vba_inspector::live_form::ModalFormAction::PositionViewport {
                    parent: Some(0), axis: 0, fraction: 1.,
                },
            },
            &mut Default::default(), None, &mut true,
        ).unwrap();
        assert_eq!(output.immediate_output, ["7\t10\t10"]);
        assert_eq!(form.viewport(Some(0)).position[0], 5.);

        let aligned = macro_.invoke_form(&mut document, worksheet, "Align", &mut form, &mut true).unwrap();
        assert_eq!(aligned.immediate_output, ["1\t1", "root\tAlignmentProbe\tTrue", "2", "380\t2\t3"]);
        assert_eq!(form.controls[1].editing.text_align, super::FormTextAlign::Center);
        assert_eq!(form.controls[3].editing.text_align, super::FormTextAlign::Right);
        assert_eq!(
            macro_
                .invoke_form(&mut document, worksheet, "Run", &mut form, &mut true)
                .unwrap()
                .immediate_output,
            [
                "frame\t-3.5\t45",
                "form\t24\t50",
                "Label1",
                "Label2",
                "380\t0.5\t9.5\t45",
                "449\t8\t9.5",
                "13",
            ]
        );
        assert_eq!((form.controls[0].left, form.controls[0].width), (4., 20.));
        assert_eq!(form.controls[1].height, 30.);
        assert_eq!(
            macro_
                .invoke_form(&mut document, worksheet, "Tabs", &mut form, &mut true)
                .unwrap()
                .immediate_output,
            ["2\t1\t0\tTrue\t-1", "3\t0", "380\t3"]
        );
        assert_eq!(
            macro_
                .invoke_form(&mut document, worksheet, "TestCycle", &mut form, &mut true)
                .unwrap()
                .immediate_output,
            ["0\t0\t0", "2\t2\t2", "380\t2", "0"],
        );
        assert_eq!(form.visibility.tab_cycles, [None, Some(6)].into());
        assert_eq!(
            macro_
                .invoke_form_with_arguments(
                    &mut document,
                    worksheet,
                    "InspectControls",
                    &[ibis_vba::Value::LongLong(1)],
                    &mut form,
                    &mut true,
                )
                .unwrap()
                .immediate_output,
            ["Label1", "Label2", "Label2", "9", "13", "9"]
        );
        assert_eq!(document.undo_len(), 0);
        assert_eq!(
            macro_
                .invoke_form(&mut document, worksheet, "GetParents", &mut form, &mut true)
                .unwrap()
                .immediate_output,
            [
                "True",
                "Frame1\tProbe",
                "True",
                "True",
                "True",
                "True",
                "True",
                "Renamed page",
                "Page details",
            ]
        );
        assert_eq!(
            macro_
                .invoke_form_with_arguments(
                    &mut document,
                    worksheet,
                    "InspectPages",
                    &[ibis_vba::Value::LongLong(1)],
                    &mut form,
                    &mut true,
                )
                .unwrap()
                .immediate_output,
            [
                "Page1\t1", "True", "True", "True", "9", "13", "449", "450", "448", "True", "9"
            ]
        );
        assert_eq!(
            macro_
                .invoke_form(&mut document, worksheet, "AddControls", &mut form, &mut true)
                .unwrap()
                .immediate_output,
            [
                "root\tLabel3\tTrue",
                "Label3\tinitialized\tFalse\tTrue",
                "frame\tInner",
                "True",
                "page\t0\tStatusLine",
                "True",
                "root\tBox\tTrue",
                "True\tTrue\t1",
                "root\tCommandButton1\tTrue",
                "CommandButton1\tContinue\tTrue\t0",
                "True\tContinue",
                "True\tConfirmOrder",
                "Confirmed",
                "9",
                "380\tConfirmOrder",
                "382\tFrame1",
                "5\tFrame1",
                "380",
                "380",
                "429",
                "5",
                "5\t5\t2",
            ]
        );
        let focus = macro_
            .invoke_form(
                &mut document,
                worksheet,
                "FocusControls",
                &mut form,
                &mut true,
            )
            .unwrap();
        assert_eq!(focus.immediate_output, ["5", "450"]);
        assert_eq!(form.take_requested_focus(), Some(3));
        assert_eq!(form.take_requested_focus(), None);
        let behavior = macro_
            .invoke_form(&mut document, worksheet, "EnterFieldBehaviorProbe", &mut form, &mut true)
            .unwrap();
        assert_eq!(behavior.immediate_output, ["0", "380\t1"]);
        assert_eq!(form.take_requested_focus_with_selection(), Some((3, Some(super::FormFocusSelection::End))));
        for (procedure, target) in [("FocusFrame", 3), ("FocusFirstChild", 4)] {
            macro_
                .invoke_form(&mut document, worksheet, procedure, &mut form, &mut true)
                .unwrap();
            assert_eq!(form.take_requested_focus(), Some(target));
        }
        macro_
            .invoke_form(
                &mut document,
                worksheet,
                "FocusEmptyFrame",
                &mut form,
                &mut true,
            )
            .unwrap();
        let focus = form.take_requested_focus().unwrap();
        assert_eq!(form.controls[focus].name, "EmptyFocusFrame");
        assert_eq!(form.child_controls(Some(focus)).count(), 0);
        form.observe_control_focus(Some(4));
        assert_eq!(
            macro_
                .invoke_form(
                    &mut document,
                    worksheet,
                    "QueryActiveFrame",
                    &mut form,
                    &mut true,
                )
                .unwrap()
                .immediate_output,
            ["Frame1\tInput2"]
        );
        assert_eq!(
            macro_
                .invoke_form(
                    &mut document,
                    worksheet,
                    "QueryActivePage",
                    &mut form,
                    &mut true,
                )
                .unwrap()
                .immediate_output,
            [
                "MultiPage1\tTrue",
                "True",
                "383\tMultiPage1",
                "383",
                "438\tProbe",
            ]
        );
        assert_eq!(form.take_requested_focus(), Some(7));
        macro_
            .invoke_form(
                &mut document,
                worksheet,
                "HideRequestedFocus",
                &mut form,
                &mut true,
            )
            .unwrap();
        assert_eq!(form.take_requested_focus(), None);
        assert_eq!(
            macro_
                .invoke_form(
                    &mut document,
                    worksheet,
                    "QueryNoActiveControl",
                    &mut form,
                    &mut true,
                )
                .unwrap()
                .immediate_output,
            ["True\tTrue"]
        );
        assert_eq!(document.undo_len(), 0);
    }

    #[test]
    fn matches_the_windows_excel_probe_for_named_calls_and_range_properties() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = include_str!("vba_inspector/fixtures/compatibility_probe.bas");
        run_workbook_macro(&mut document, worksheet, source, "CompatNative", &[]).unwrap();
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        for (row, value) in [
            "15|True",
            "1.250|0.000",
            "True|=A1*2|2.5",
            "-2147220991|Probe|custom",
            "0|True",
        ]
        .into_iter()
        .enumerate()
        {
            assert_eq!(
                sheet.cell(row as u32, 3).unwrap().value,
                CellValue::Text(value.into())
            );
        }
    }

    #[test]
    fn formula_presence_includes_blank_cells_and_reads_pending_formula_edits() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Sub Main()
    Debug.Print Range("A1:B2").HasFormula
    Range("B1").Formula = "=2+3"
    Range("B2").Formula = "=B1"
    Debug.Print Range("B1:B2").HasFormula, IsNull(Range("A1:B2").HasFormula)
    Debug.Print IsNull(Columns(2).HasFormula), Columns(1).HasFormula
    Range("B2").ClearContents
    Debug.Print IsNull(Range("B1:B2").HasFormula), Range("B2").HasFormula
End Sub
"#;
        let result = run_workbook_macro(&mut document, worksheet, source, "Main", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["False", "True\tTrue", "True\tFalse", "True\tFalse"]
        );
        assert_eq!(document.undo_len(), 1);
    }

    #[test]
    fn formula_text_and_number_format_use_the_staged_workbook_and_share_undo() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Sub Main()
    Range("A1:A2").Value = 1.25
    Range("A1:A2").NumberFormat = "0.000"
    Debug.Print Range("A1:A2").Text, Range("A1:A2").NumberFormat
    Range("A2").NumberFormat = "0.0"
    Debug.Print IsNull(Range("A1:A2").Text), IsNull(Range("A1:A2").NumberFormat)
    Range("B1").Formula = "=A1*2"
    Debug.Print Range("B1").Formula, Range("B1").Value2, Range("A1").Formula
    Debug.Print Range("C1").Formula = ""
    Range("C1:C2").Formula = "=1"
    Debug.Print Range("C1").Formula, Range("C2").Formula, Range("C2").Value2
End Sub
"#;
        let result = run_workbook_macro(&mut document, worksheet, source, "Main", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "1.250\t0.000",
                "True\tTrue",
                "=A1*2\t2.5\t1.25",
                "True",
                "=1\t=1\t1"
            ]
        );
        assert!(document.undo());
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert!(sheet.cell(0, 0).is_none());
        assert!(sheet.cell(0, 1).is_none());
        assert!(document.redo());
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(sheet.cell(0, 1).unwrap().value, CellValue::Number(2.5));
    }

    #[cfg(windows)]
    #[test]
    fn vba_external_automation_classes_apply_member_grants_in_a_workbook() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim ns As Object, xs As Object
    Set ns = CreateObject("Msxml2.MXNamespaceManager.6.0")
    ns.declarePrefix "p", "urn:first"
    ns.pushContext
    ns.declarePrefix "p", "urn:second"
    Debug.Print ns.getURI("p")
    ns.popContext
    Debug.Print ns.getURI("p")
    Set xs = CreateObject("System.Collections.ArrayList")
    xs.Add "B"
    xs.Add "A"
    xs.Sort
    Debug.Print xs.Count, xs.Item(0)
    xs.Item(0) = "X"
    Debug.Print xs.Item(0)
    xs.Clear
    Debug.Print xs.Count
    On Error Resume Next
    xs.Capacity = 1000
    Debug.Print Err.Number
End Sub
"#;
        let output = run_workbook_macro(&mut document, worksheet, source, "Probe", &[]).unwrap();
        assert_eq!(output.immediate_output, ["urn:second", "urn:first", "2\tA", "X", "0", "438"]);
    }

    #[cfg(windows)]
    #[test]
    fn independent_vba_invokes_the_native_dictionary_through_the_workbook_host() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let mut session = WorkbookMacro::load(
            r#"
Option Explicit
Private dictionary As Object, child As Object
Sub Create()
    Set dictionary = CreateObject(ServerName:="", Class:="Scripting.Dictionary")
    dictionary.Add Item:=5, Key:="first"
    dictionary("first") = dictionary("first") + 2
    Set child = CreateObject("Scripting.Dictionary")
    child.Add "value", 19
    dictionary.Add "child", child
End Sub
Sub Read()
    Dim recovered As Object
    Set recovered = dictionary.Item(Key:="child")
    Debug.Print recovered Is child, recovered("value")
    Debug.Print dictionary.Exists(Key:="first"), dictionary.Item(Key:="first"), dictionary.Count
End Sub
"#,
        )
        .unwrap();
        session
            .invoke(&mut document, worksheet, "Create", &[])
            .unwrap();
        assert_eq!(
            session
                .invoke(&mut document, worksheet, "Read", &[])
                .unwrap()
                .immediate_output,
            ["True\t19", "True\t7\t2"]
        );
    }

    #[cfg(not(windows))]
    #[test]
    fn independent_vba_reports_unavailable_com_activation() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"Sub Probe()
Dim d As Object
Set d = CreateObject("Unavailable.UnknownClass")
End Sub"#,
            "Probe",
            &[],
        );
        assert!(matches!(result, Err(WorkbookMacroError::Runtime(error)) if error.number == 429));
    }

    #[test]
    fn independent_vba_worksheet_reads_pending_edits_and_undoes_one_macro() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Run()
    Range("A1").Value2 = 7
    Cells(1, 2) = Range("A1") + 2
    Debug.Print Range("B1").Address, Cells(1, 2).Value2
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, id, source, "Run", &[]).unwrap();
        assert_eq!(result.immediate_output, ["$B$1\t9"]);
        assert!(workbook.undo());
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        assert!(sheet.cell(0, 0).is_none() && sheet.cell(0, 1).is_none());
    }

    #[test]
    fn worksheet_macro_uses_search_and_math_intrinsics_on_cell_values() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Sub Main()
    Range("A1").Value = "product-A=81"
    Dim pos As Long
    pos = InStrRev(Range("A1").Value, "=")
    Range("B1").Value2 = VBA.Sqr(Mid$(Range("A1").Value, pos + 1))
    Range("C1").Value = Replace(Left$(Range("A1").Value, pos - 1), "PRODUCT-", "", compare:=vbTextCompare)
End Sub
"#;
        run_workbook_macro(&mut document, worksheet, source, "Main", &[]).unwrap();
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(sheet.cell(0, 1).unwrap().value, CellValue::Number(9.));
        assert_eq!(sheet.cell(0, 2).unwrap().value, CellValue::Text("A".into()));
        assert!(document.undo());
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert!(sheet.cell(0, 1).is_none() && sheet.cell(0, 2).is_none());
    }

    #[test]
    fn vba_workbook_date1904_refreshes_dates_and_keeps_existing_serials() {
        let opened = ibis_formats::open(ibis_formats::blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let source = r#"
Sub Configure()
    Dim other As Worksheet
    Set other = Worksheets.Add(After:=Worksheets(1))
    Worksheets(1).Range("A1").Value2 = 1462
    Worksheets(1).Range("A1").NumberFormat = "yyyy-mm-dd"
    other.Range("B1").Formula = "=DATE(1904,1,1)"
End Sub
Sub ReadDates()
    Debug.Print ThisWorkbook.Date1904, Worksheets(1).Range("A1").Value2
    Debug.Print Worksheets(1).Range("A1").Text, Worksheets(2).Range("B1").Value2
End Sub
Sub SwitchTo1904()
    ActiveWorkbook.Date1904 = True
    On Error Resume Next
    ActiveWorkbook.Date1904 = "invalid"
    Debug.Print Err.Number, ActiveWorkbook.Date1904
End Sub
Sub SwitchTo1900()
    ThisWorkbook.Date1904 = False
End Sub
"#;
        let run = |workbook: &mut Document, procedure| {
            let sheet = workbook.presentation().slides[0].id;
            run_workbook_macro(workbook, sheet, source, procedure, &[])
                .unwrap()
                .immediate_output
        };
        let old = ["False\t1462", "1904-01-01\t1462"];
        let new = ["True\t1462", "1908-01-02\t0"];
        run(&mut workbook, "Configure");
        assert_eq!(run(&mut workbook, "ReadDates"), old);
        assert_eq!(run(&mut workbook, "SwitchTo1904"), ["13\tTrue"]);
        assert_eq!(run(&mut workbook, "ReadDates"), new);
        let undo_count = workbook.undo_len();
        run(&mut workbook, "SwitchTo1904");
        assert_eq!(workbook.undo_len(), undo_count);
        assert!(workbook.undo());
        assert_eq!(run(&mut workbook, "ReadDates"), old);
        assert!(workbook.redo());
        assert_eq!(run(&mut workbook, "ReadDates"), new);

        let bytes = opened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let reopened = ibis_formats::open(bytes).unwrap();
        let mut workbook = Document::new(reopened.presentation);
        assert_eq!(run(&mut workbook, "ReadDates"), new);
        run(&mut workbook, "SwitchTo1900");
        let bytes = reopened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let mut workbook = Document::new(ibis_formats::open(bytes).unwrap().presentation);
        assert_eq!(run(&mut workbook, "ReadDates"), old);
    }

    #[test]
    fn vba_create_object_binds_named_arguments_and_rejects_remote_activation() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Sub Check()
    Dim instance As Object
    On Error Resume Next
    Set instance = VBA.CreateObject(ServerName:="remote", Class:="Scripting.Dictionary")
    Debug.Print Err.Number
    Err.Clear
    Set instance = CreateObject(ServerName:="")
    Debug.Print Err.Number
    Err.Clear
    Set instance = VBA.Interaction.CreateObject(Class:="Scripting.Dictionary", ServerName:=42)
    Debug.Print Err.Number
End Sub
"#,
            "Check",
            &[],
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["429", "449", "13"]);
    }

    #[test]
    fn vba_workbook_date1904_saves_recalculated_hidden_sheet_caches() {
        use ibis_doc_model::{Command, SheetCommand};

        let opened = ibis_formats::open(ibis_formats::blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub Configure()
    Dim hidden As Worksheet
    Set hidden = Worksheets.Add(After:=Worksheets(1))
    hidden.Name = "DateCache"
    hidden.Range("B1").Formula = "=DATE(1904,1,1)"
End Sub
Sub ChangeEpoch()
    ThisWorkbook.Date1904 = True
End Sub
"#;
        run_workbook_macro(&mut workbook, sheet, source, "Configure", &[]).unwrap();
        let bytes = opened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let opened = ibis_formats::open(bytes).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let second = &workbook.presentation().slides[1];
        workbook
            .execute(vec![Command::Sheet(SheetCommand::HideSheet {
                sheet: second.id,
                index: 1,
                hidden: true,
                shape: second.shapes[0].id,
            })])
            .unwrap();
        let bytes = opened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let opened = ibis_formats::open(bytes).unwrap();
        let mut workbook = Document::new(opened.presentation);
        fn hidden_value(workbook: &Document) -> &CellValue {
            &workbook.presentation().workbook.as_ref().unwrap().sheets[1]
                .hidden
                .as_ref()
                .unwrap()
                .cell(0, 1)
                .unwrap()
                .value
        }
        assert_eq!(hidden_value(&workbook), &CellValue::Number(1462.));
        let sheet = workbook.presentation().slides[0].id;
        run_workbook_macro(&mut workbook, sheet, source, "ChangeEpoch", &[]).unwrap();
        assert_eq!(hidden_value(&workbook), &CellValue::Number(0.));
        let bytes = opened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let reopened = Document::new(ibis_formats::open(bytes).unwrap().presentation);
        assert_eq!(reopened.presentation().slides.len(), 1);
        assert_eq!(hidden_value(&reopened), &CellValue::Number(0.));
    }

    #[test]
    fn worksheet_value_coerces_date_and_currency_formats_but_value2_keeps_numbers() {
        for date1904 in [false, true] {
            let mut presentation = blank(Kind::Workbook);
            std::sync::Arc::make_mut(presentation.workbook.as_mut().unwrap()).date1904 = date1904;
            let mut document = Document::new(presentation);
            let worksheet = document.presentation().slides[0].id;
            let source = r#"
Sub Main()
    Dim items As Variant
    Range("A1").Value2 = 45000.5
    Range("A1").NumberFormat = "yyyy-mm-dd hh:mm"
    Range("A2").Value2 = 1.23456
    Range("A2").NumberFormat = "$0.00"
    Range("A3").Value2 = 0.5
    Range("A3").NumberFormat = "hh:mm"
    items = Range("A1:A3").Value
    Debug.Print VarType(items(1, 1)), CDbl(items(1, 1)), Range("A1").Value2
    Debug.Print VarType(items(2, 1)), items(2, 1), Range("A2").Value2
    Debug.Print VarType(items(3, 1)), Hour(items(3, 1)), Range("A3").Value2
    Range("A4").NumberFormat = "yyyy-mm-dd hh:mm"
    Range("A4").Value = CDate(45000.5)
    Debug.Print CDbl(Range("A4").Value), Range("A4").Value2
    Range("A5:A6").NumberFormat = "[>=10]yyyy-mm-dd;[$CHF-807]0.00000"
    Range("A5").Value2 = 45000
    Range("A6").Value2 = 1.23456
    Debug.Print VarType(Range("A5").Value), VarType(Range("A6").Value), Range("A6").Value
End Sub
"#;
            let output = run_workbook_macro(&mut document, worksheet, source, "Main", &[]).unwrap();
            assert_eq!(
                output.immediate_output,
                [
                    if date1904 {
                        "7\t46462.5\t45000.5"
                    } else {
                        "7\t45000.5\t45000.5"
                    },
                    "6\t1.2346\t1.23456",
                    "5\t12\t0.5",
                    if date1904 {
                        "45000.5\t43538.5"
                    } else {
                        "45000.5\t45000.5"
                    },
                    "7\t6\t1.2346",
                ],
            );
        }
    }

    #[test]
    fn worksheet_value_matches_excel_1904_epoch_and_currency_half_cents() {
        let mut presentation = blank(Kind::Workbook);
        std::sync::Arc::make_mut(presentation.workbook.as_mut().unwrap()).date1904 = true;
        let mut document = Document::new(presentation);
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Sub Run()
    Range("A1:A4").NumberFormat = "yyyy-mm-dd hh:mm:ss"
    Range("A1").Value2 = 0
    Range("A2").Value2 = 1.5
    Range("A3").Value2 = -1.5
    Range("A4").Value = #1/2/1904 12:00:00 PM#
    Debug.Print VarType(Range("A1").Value), CDbl(Range("A1").Value)
    Debug.Print CDbl(Range("A2").Value), CDbl(Range("A3").Value), Range("A4").Value2
    Range("A5:A8").NumberFormat = "$0.0000"
    Range("A5").Value = CCur(1.225)
    Range("A6").Value = CCur(-1.225)
    Range("A7").Value = CCur(1.235)
    Range("A8").Value = CCur(-1.235)
    Debug.Print Range("A5").Value2, Range("A6").Value2, Range("A7").Value2, Range("A8").Value2
End Sub
"#;
        let result = run_workbook_macro(&mut document, worksheet, source, "Run", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["7\t0", "1463.5\t1460.5\t1.5", "1.23\t-1.23\t1.24\t-1.24"]
        );
    }

    #[test]
    fn vba_whole_column_validation_edits_preserve_split_rules() {
        let mut doc = Document::new(blank(Kind::Workbook));
        let sheet = doc.presentation().slides[0].id;
        let source = r#"Sub EditColumn()
    Columns("B").Validation.Add xlValidateWholeNumber, xlValidAlertStop, xlBetween, 1, 10
    Columns("B").Validation.InputTitle = "original"
    Range("B20").Validation.Delete
    On Error Resume Next
    Columns("B").Validation.InputTitle = "invalid"
    Debug.Print Err.Number
    On Error GoTo 0
    Range("B1:B19,B21:B1048576").Validation.InputTitle = "split"
    Debug.Print Range("B1").Validation.InputTitle, Range("B1048576").Validation.InputTitle
    Columns("B").Validation.Delete
End Sub"#;
        let result = run_workbook_macro(&mut doc, sheet, source, "EditColumn", &[]).unwrap();
        assert_eq!(result.immediate_output, ["1004", "split\tsplit"]);
        assert!(ibis_doc_model::sheet_calc::sheet_of_slide(&doc.presentation().slides[0]).unwrap().validations.is_empty());
    }

    #[test]
    fn special_cells_matches_validation_and_format_rules_within_the_range() {
        use ibis_doc_model::sheet::{CellRange, CfKind, CfRule, ConditionalFormat, Validation};
        let mut presentation = blank(Kind::Workbook);
        let worksheet = presentation.slides[0].id;
        let sheet = ibis_doc_model::sheet_command::sheet_mut(&mut presentation, worksheet).unwrap();
        let cell = |row, column| CellRange {
            first_row: row,
            last_row: row,
            first_column: column,
            last_column: column,
        };
        for (row, bound) in [(0, "5"), (1, "5"), (2, "10"), (3, "5")] {
            sheet.validations.push(Validation {
                ranges: vec![cell(row, 0)],
                kind: "whole".into(),
                operator: "lessThan".into(),
                formula1: Some(bound.into()),
                ..Default::default()
            });
        }
        for (column, priority) in [(0, 1), (1, 1), (2, 2), (3, 1)] {
            sheet.conditional.push(ConditionalFormat {
                ranges: vec![cell(0, column)],
                rules: vec![CfRule {
                    kind: CfKind::Duplicate,
                    priority,
                    stop: false,
                    style: None,
                }],
                ..Default::default()
            });
        }
        let mut document = Document::new(presentation);
        let output = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Sub Run()
    Debug.Print Range("A1:A3").SpecialCells(xlCellTypeAllValidation).Address
    Debug.Print Range("A1:A3").SpecialCells(xlCellTypeSameValidation).Address
    Debug.Print Range("A1:C1").SpecialCells(xlCellTypeAllFormatConditions).Address
    Debug.Print Range("A1:C1").SpecialCells(xlCellTypeSameFormatConditions).Address
End Sub
"#,
            "Run",
            &[],
        )
        .unwrap();
        assert_eq!(
            output.immediate_output,
            ["$A$1:$A$3", "$A$1:$A$2", "$A$1:$C$1", "$A$1"]
        );
        assert_eq!(document.undo_len(), 0);
    }

    #[test]
    fn uses_entire_rows_and_columns_to_hide_grid_axes() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let worksheet = workbook.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut workbook,
            worksheet,
            r#"
Option Explicit
Sub Run()
    Range("A1") = 1
    Range("A2") = 2
    Range("A3") = 3
    Range("D1").Formula = "=SUBTOTAL(109,A1:A3)"
    Rows(2).Hidden = True
    Rows(2).Hidden = True
    Debug.Print Range("B2").EntireRow.Address, Rows(2).Hidden, IsNull(Range("A1:A3").EntireRow.Hidden)
    Debug.Print Range("D1").Value2
    Range("A10000").EntireRow.Hidden = True
    Debug.Print Rows(10000).Hidden
    Rows(10000).Hidden = False
    Debug.Print Rows(10000).Hidden
    ActiveSheet.Protect AllowFormattingColumns:=True
    Range("B2").EntireColumn.Hidden = True
    Debug.Print Range("B2").EntireColumn.Address, Columns("B").Hidden
    On Error Resume Next
    Rows(2).Hidden = False
    Debug.Print Err.Number, Rows(2).Hidden
    Err.Clear
    Range("A1").Hidden = True
    Debug.Print Err.Number
End Sub
"#,
            "Run",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "$2:$2\tTrue\tTrue",
                "4",
                "True",
                "False",
                "$B:$B\tTrue",
                "1004\tTrue",
                "1004"
            ]
        );
        assert_eq!(workbook.undo_len(), 1);
        assert!(workbook.undo());
        let sheet = sheet_of_slide(workbook.presentation().slide(worksheet).unwrap()).unwrap();
        assert!(!sheet.is_row_hidden(1));
        assert!(!sheet.is_col_hidden(1));
        assert!(sheet.rows.len() < 10_000);
    }

    #[test]
    fn special_cells_visible_excludes_hidden_rows_and_columns() {
        use ibis_doc_model::{Command, SheetCommand, sheet_command::Axis};
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        document
            .execute(
                [Axis::Rows, Axis::Columns]
                    .into_iter()
                    .map(|axis| {
                        Command::Sheet(SheetCommand::SetSize {
                            sheet: worksheet,
                            axis,
                            first: 1,
                            last: 1,
                            size: 0,
                        })
                    })
                    .collect(),
            )
            .unwrap();
        let output = run_workbook_macro(
            &mut document, worksheet,
            "Sub Run()\nDebug.Print Range(\"A1:C3\").SpecialCells(xlCellTypeVisible).Address\nEnd Sub",
            "Run", &[],
        ).unwrap();
        assert_eq!(output.immediate_output, ["$A$1,$C$1,$A$3,$C$3"]);
    }

    #[test]
    fn special_cells_returns_merged_areas_and_filtered_values() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source =
            include_str!("../../ibis-vba/tests/fixtures/worksheet_special_cells_parity.bas");
        let output = run_workbook_macro(
            &mut document,
            worksheet,
            source,
            "WorksheetSpecialCellsParity",
            &[],
        )
        .unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "constants\t$A$1:$B$2,$D$3\t2",
                "text-logical\t$C$1:$C$2",
                "formula-error\t$C$3",
                "blanks\t$D$2,$A$3:$B$3",
                "last\t$D$3",
                "used\t$A$1:$D$3",
                "relative\t$C$2",
                "no match\t1004",
            ]
        );
        assert_eq!(document.undo_len(), 1);
    }

    #[test]
    fn finds_notes_and_thread_replies_without_creating_cells() {
        use ibis_doc_model::sheet::{SheetComment, ThreadPost, ThreadedComment};
        let mut presentation = blank(Kind::Workbook);
        let worksheet = presentation.slides[0].id;
        let sheet = ibis_doc_model::sheet_command::sheet_mut(&mut presentation, worksheet).unwrap();
        sheet.comments.push(SheetComment {
            row: 1,
            column: 1,
            text: "legacy invoice note".into(),
            ..Default::default()
        });
        sheet.threads.push(ThreadedComment {
            row: 2,
            column: 2,
            posts: vec![
                ThreadPost {
                    text: "question".into(),
                    ..Default::default()
                },
                ThreadPost {
                    text: "invoice reply".into(),
                    ..Default::default()
                },
            ],
            ..Default::default()
        });
        let mut document = Document::new(presentation);
        let source = r#"
Sub Run()
    Dim area As Range
    Set area = Range("A1:C3")
    Debug.Print area.Find("invoice", LookIn:=xlComments).Address
    Debug.Print area.Find("invoice", LookIn:=xlCommentsThreaded).Address
    Debug.Print area.FindNext(Range("C3")).Address
    Debug.Print area.Find("invoice", LookIn:=xlValues) Is Nothing
End Sub
"#;
        let output = run_workbook_macro(&mut document, worksheet, source, "Run", &[]).unwrap();
        assert_eq!(output.immediate_output, ["$B$2", "$C$3", "$C$3", "True"]);
        assert_eq!(document.undo_len(), 0);
    }

    #[test]
    fn finds_and_revisits_matches_in_range_order() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = include_str!("../../ibis-vba/tests/fixtures/worksheet_find_parity.bas");
        let output =
            run_workbook_macro(&mut document, worksheet, source, "WorksheetFindParity", &[])
                .unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "first\t$B$1",
                "next\t$A$2",
                "previous\t$B$1",
                "columns\t$A$2",
                "saved\t$B$1",
                "escaped\t$C$2",
                "formula\t$B$2",
                "missing\tTrue",
            ]
        );
        let output = run_workbook_macro(
            &mut document,
            worksheet,
            source,
            "WorksheetFindWidthParity",
            &[],
        )
        .unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "match-width\t$D$1",
                "saved-width\t$D$1",
                "ignore-width\t$D$2",
                "continue-width\t$D$1",
                "voiced-kana\t$D$3",
                "fullwidth-literal\t$D$4",
                "circled-number\tTrue",
            ]
        );
    }

    #[test]
    fn vba_worksheet_dates_cell_probe_matches_native_output() {
        use ibis_doc_model::sheet_calc::sheet_of_slide;

        let source = include_str!("../../ibis-vba/tests/fixtures/worksheet_dates_cells.bas");
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        run_workbook_macro(&mut document, worksheet, source, "CaptureWorksheetDates", &[])
            .unwrap();
        let rust = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        // Compare persisted numeric values instead of locale-sensitive debug strings.
        let read = |sheet: &ibis_doc_model::Sheet, row, column| {
            sheet.cell(row, column).map(|cell| cell.value.clone())
        };
        for row in 0..27 {
            assert!(
                matches!(read(rust, row, 4), Some(CellValue::Number(_))),
                "Missing worksheet VBA subtype at E{}",
                row + 1
            );
            assert!(
                matches!(read(rust, row, 5), Some(CellValue::Number(_))),
                "Missing worksheet VBA numeric result at F{}",
                row + 1
            );
        }
        for (row, serial) in [(11, 1460.75), (12, -0.5), (13, 0.), (14, 0.5), (15, 1463.)] {
            assert_eq!(read(rust, row, 4), Some(CellValue::Number(7.)));
            assert_eq!(read(rust, row, 5), Some(CellValue::Number(serial)));
        }
        if let Some(path) = std::env::var_os("IBIS_VBA_WORKSHEET_DATES_EXCEL_RESULT") {
            let native = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
            let native = sheet_of_slide(&native.presentation.slides[0]).unwrap();
            for row in 0..31 {
                for column in 4..7 {
                    let left = read(rust, row, column).unwrap_or(CellValue::Empty);
                    let right = read(native, row, column).unwrap_or(CellValue::Empty);
                    assert_eq!(
                        left,
                        right,
                        "Excel worksheet date or currency value at {}{}",
                        char::from(b'A' + column as u8),
                        row + 1
                    );
                }
            }
        }
    }

    #[test]
    fn reports_early_worksheet_dates_and_currency_writes_for_native_comparison() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = include_str!("../../ibis-vba/tests/fixtures/worksheet_dates_parity.bas");
        let output = run_workbook_macro(
            &mut document,
            worksheet,
            source,
            "WorksheetDatesParity",
            &[],
        )
        .unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "serial\t-1.25\t7\t-1.25",
                "serial\t0\t7\t0",
                "serial\t0.5\t7\t0.5",
                "serial\t1\t7\t1",
                "serial\t59.5\t7\t59.5",
                "serial\t60\t7\t60",
                "serial\t60.5\t7\t60.5",
                "serial\t61\t7\t61",
                "time\t5\t0.5",
                "currency\t6\t1.23",
                "raw-currency\t6\t1.23456",
                "date-write\t2.5\t\t1004",
            ],
        );
    }

    #[test]
    fn range_text_uses_the_display_width_without_changing_the_value() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        document
            .execute(vec![ibis_doc_model::Command::Sheet(
                ibis_doc_model::SheetCommand::SetSize {
                    sheet: worksheet,
                    axis: ibis_doc_model::sheet_command::Axis::Columns,
                    first: 0,
                    last: 0,
                    size: 24 * ibis_doc_model::EMU_PER_POINT,
                },
            )])
            .unwrap();
        let source = r#"
Sub Main()
    Range("A1:B1").Value2 = 123.45
    Range("A1:B1").NumberFormat = "$0.00"
    Debug.Print Left$(Range("A1").Text, 1), Range("A1").Value2
    Debug.Print Range("B1").Text, IsNull(Range("A1:B1").Text)
    Range("A2").Value2 = "text overflows into the next cell"
    Debug.Print Range("A2").Text
    Range("A3").Value2 = 1.1234567
    Debug.Print Len(Range("A3").Text) < Len(CStr(Range("A3").Value2))
End Sub
"#;
        let output = run_workbook_macro(&mut document, worksheet, source, "Main", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "#\t123.45",
                "$123.45\tTrue",
                "text overflows into the next cell",
                "True",
            ]
        );
    }

    #[test]
    fn reads_first_area_and_assigns_two_dimensional_values_and_formulas() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Option Base 0
Sub Main()
    Dim items(-1 To 0, 5 To 6) As Variant
    Dim result() As Variant
    items(-1, 5) = 1
    items(-1, 6) = "x"
    items(0, 5) = True
    items(0, 6) = CVErr(xlErrDiv0)
    Range("A1:C2").Value(RangeValueDataType:=xlRangeValueDefault) = items
    result = Range("A1:C2,Z1").Value2
    Debug.Print LBound(result, 1), LBound(result, 2), UBound(result, 1), UBound(result, 2)
    Debug.Print result(1, 1), result(1, 2), result(2, 1), result(2, 2), result(1, 3)
    items(-1, 5) = "=A1+3"
    Range("E1:F2").Formula = items
    result = Range("E1:F2").Formula
    Debug.Print result(1, 1), result(1, 2), Range("E1").Value2
End Sub
"#;
        let output = run_workbook_macro(&mut document, worksheet, source, "Main", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "1\t1\t2\t3",
                "1\tx\tTrue\tError 2007\tError 2042",
                "=A1+3\tx\t4"
            ]
        );
        assert_eq!(document.undo_len(), 1);
    }

    #[test]
    fn assigns_a_one_dimensional_array_as_a_row() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = include_str!("../../ibis-vba/tests/fixtures/worksheet_array_parity.bas");
        let output = run_workbook_macro(
            &mut document,
            worksheet,
            source,
            "WorksheetArrayParity",
            &[],
        )
        .unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "row\t2\t4\tTrue",
                "next-row\tFalse\tFalse",
                "formula\t=A1+B1\t6",
                "multi-area\t0\t2\t2\t4",
            ]
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert!(sheet.cell(0, 0).is_none());
    }

    #[test]
    fn rejects_an_invalid_array_element_without_committing_earlier_cells() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Sub Main()
    Dim items(1 To 1, 1 To 2) As Variant
    items(1, 1) = 7
    items(1, 2) = CVErr(1)
    On Error Resume Next
    Range("A1:B1").Value2 = items
    Debug.Print Err.Number, IsEmpty(Range("A1").Value2)
End Sub
"#;
        let output = run_workbook_macro(&mut document, worksheet, source, "Main", &[]).unwrap();
        assert_eq!(output.immediate_output, ["13\tTrue"]);
        assert_eq!(document.undo_len(), 0);
    }

    #[test]
    fn independent_vba_accepts_numeric_subtypes_as_cell_values_and_indices() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Sub Main()
    Cells(CByte(1), 1).Value2 = CByte(255)
    Cells(1, CSng(2)).Value2 = CSng(3.25)
    Cells(1, CLngPtr(3)).Value2 = CLngPtr(27)
    Cells(1, 4).Value2 = CCur("1.2345")
    Cells(1, 5).Value2 = CDate(45000.5)
    Cells(1, 6).Value2 = CDec("3.5")
    Debug.Print Cells(1, 1).Value2, Cells(1, 2).Value2, Cells(1, 3).Value2
    Debug.Print Cells(1, 4).Value2, Cells(1, 5).Value2, Cells(1, 6).Value2
End Sub
"#;
        let output = run_workbook_macro(&mut document, worksheet, source, "Main", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            ["255\t3.25\t27", "1.2345\t45000.5\t3.5"]
        );
        assert_eq!(document.undo_len(), 1);
    }

    #[test]
    fn independent_vba_worksheet_writes_and_clears_rectangles_in_one_undo_step() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Sub Main()
    Range(Cells(2, 2), Cells(1, 1)).Value2 = 9
    Range("A2:B2").ClearContents
    Debug.Print Range("$b$2:a1").Address, Range("A1:B2").Count, Cells(1, 2), Cells(2, 2)
    Debug.Print Range("A1:XFD1048576").CountLarge
End Sub
"#;
        let output = run_workbook_macro(&mut document, worksheet, source, "Main", &[]).unwrap();
        assert_eq!(
            output.immediate_output,
            ["$A$1:$B$2\t4\t9\t", "17179869184"]
        );
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(
            sheet.cell(0, 0).unwrap().value,
            ibis_doc_model::CellValue::Number(9.0)
        );
        assert!(
            sheet
                .cell(1, 1)
                .is_none_or(|cell| cell.value == ibis_doc_model::CellValue::Empty)
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert!(sheet.cell(0, 0).is_none());
    }

    #[test]
    fn independent_vba_worksheet_refuses_overflow_and_range_writes_over_budget() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        for (statement, expected) in [
            ("Debug.Print Range(\"A1:XFD1048576\").Count", 6),
            ("Range(\"A1:A4097\") = 1", 28),
            ("Range(\"A1:B0\") = 1", 1004),
        ] {
            let source = format!("Sub Main()\nRange(\"B1\") = 2\n{statement}\nEnd Sub");
            let error =
                run_workbook_macro(&mut document, worksheet, &source, "Main", &[]).unwrap_err();
            assert!(
                matches!(error, WorkbookMacroError::Runtime(error) if error.number == expected)
            );
            assert_eq!(document.undo_len(), 0);
        }
        let text = "x".repeat(3000);
        let source = format!("Sub Main()\nRange(\"A1:A4096\") = \"{text}\"\nEnd Sub");
        let error = run_workbook_macro(&mut document, worksheet, &source, "Main", &[]).unwrap_err();
        assert!(matches!(error, WorkbookMacroError::Runtime(error) if error.number == 14));
        assert_eq!(document.undo_len(), 0);
    }

    #[test]
    fn independent_vba_worksheet_saved_range_remains_on_original_sheet() {
        let mut presentation = blank(Kind::Workbook);
        let first = presentation.slides[0].id;
        let mut other = presentation.slides[0].clone();
        let second = ibis_doc_model::SlideId(first.0 + 400);
        other.id = second;
        presentation.slides.push(other);
        let mut document = Document::new(presentation);
        let mut macro_session = WorkbookMacro::load(
            r#"
Option Explicit
Private retained As Object
Sub Remember()
    Set retained = Range("A1")
End Sub
Sub UseReference()
    Dim aliasRef As Object
    Set aliasRef = retained
    Debug.Print aliasRef Is retained
    Set retained = Nothing
    Debug.Print retained Is Nothing
    aliasRef.Value2 = 7
    Debug.Print aliasRef.Value2
End Sub
Sub BadReference()
    Debug.Print retained.Address
End Sub
"#,
        )
        .unwrap();
        macro_session
            .invoke(&mut document, first, "Remember", &[])
            .unwrap();
        let result = macro_session
            .invoke(&mut document, second, "UseReference", &[])
            .unwrap();
        assert_eq!(result.immediate_output, ["True", "True", "7"]);
        let first_sheet = sheet_of_slide(document.presentation().slide(first).unwrap()).unwrap();
        let second_sheet = sheet_of_slide(document.presentation().slide(second).unwrap()).unwrap();
        assert_eq!(
            first_sheet.cell(0, 0).unwrap().value,
            ibis_doc_model::CellValue::Number(7.0)
        );
        assert!(second_sheet.cell(0, 0).is_none());
        let error = macro_session
            .invoke(&mut document, second, "BadReference", &[])
            .unwrap_err();
        assert!(matches!(error, WorkbookMacroError::Runtime(error) if error.number == 91));
    }

    #[test]
    fn vba_range_dirty_tracks_pending_formulas_and_respects_calculation_modes() {
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let macro_source = r#"
Option Explicit
Sub Check()
    Dim state As Excel.XlCalculationState
    Range("A1").Value2 = 1
    Range("B1").Formula = "=A1+1"
    Range("B3").Formula = "=9*7"
    Application.Calculation = xlCalculationManual
    state = Application.CalculationState
    Debug.Print state = xlDone
    Range("A1").Value2 = 9
    Debug.Print Range("B1").Value2, CalculationState = xlPending
    Range("B1,B3").Dirty
    Range("B1").Calculate
    Debug.Print Range("B1").Value2, CalculationState = xlPending
    Range("B3").Calculate
    Debug.Print Range("B3").Value2, CalculationState = xlDone
    Application.Calculation = xlCalculationAutomatic
    Range("B1,B3").Dirty
    Debug.Print CalculationState = xlDone
    On Error Resume Next
    Range("B1").Dirty 1
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, macro_source, "Check", &[]).unwrap();
        assert_eq!(result.immediate_output, [
            "True", "2	True", "10	True", "63	True", "True", "450",
        ]);
    }

    #[test]
    fn vba_range_dirty_preserves_pending_formulas_in_xlsx() {
        let opened = ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub MakePending()
    Range("A1").Value2 = 2
    Range("B1").Formula = "=A1*3"
    Range("B2").Formula = "=5+6"
    Application.Calculation = xlCalculationManual
    Application.CalculateBeforeSave = False
    Range("A1").Value2 = 10
    Range("B2").Dirty
End Sub
Sub Complete()
    Debug.Print CalculationState = xlPending, Range("B1").Value2
    Range("B2").Calculate
    Debug.Print CalculationState = xlPending
    Range("B1").Calculate
    Debug.Print CalculationState = xlDone, Range("B1").Value2
End Sub
"#;
        run_workbook_macro(&mut document, sheet, source, "MakePending", &[]).unwrap();
        let bytes = opened.source.save(document.presentation(), Default::default()).unwrap();
        let reopened = ibis_formats::open(bytes).unwrap();
        let mut document = Document::new(reopened.presentation);
        let sheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(&mut document, sheet, source, "Complete", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True	6", "True", "True	30"]);
        let bytes = reopened.source.save(document.presentation(), Default::default()).unwrap();
        let restored = ibis_formats::open(bytes).unwrap();
        let sheet = ibis_doc_model::sheet_calc::sheet_of_slide(&restored.presentation.slides[0]).unwrap();
        assert!(!sheet.has_pending_calculation());
    }

    #[test]
    fn workbook_and_sheet_code_names_resolve_stable_project_objects() {
        use ibis_doc_model::{Command, SheetCommand};

        let mut document = Document::new(blank(Kind::Workbook));
        let first = document.presentation().slides[0].id;
        let second = document.ids().new_slide_id();
        let shape = document.ids().new_shape_id();
        document
            .execute(vec![Command::Sheet(SheetCommand::AddSheet {
                index: 1,
                name: "Sales".into(),
                sheet: second,
                shape,
            })])
            .unwrap();
        let runtime = super::WorkbookEventRuntime::default();
        runtime.set_code_names(
            Some("SalesBook".into()),
            vec![(second, "SalesModule".into())],
        );

        let mut runner = WorkbookMacro::load(
            r#"
Option Explicit
Sub Main()
    Dim data As Worksheet
    Set data = salesmodule
    Debug.Print SalesBook Is ThisWorkbook, SalesBook.CodeName, data.CodeName
    data.Name = "Renamed"
    Debug.Print Worksheets("Renamed") Is SalesModule, SalesModule.CodeName
    SalesModule.Range("A1").Value2 = 26
    Debug.Print SalesModule.Range("A1").Value2
    On Error Resume Next
    SalesModule.CodeName = "NewCode"
    Debug.Print Err.Number, SalesModule.CodeName
End Sub
"#,
        )
        .unwrap();
        runtime.bind(&mut runner);
        let result = runner.invoke(&mut document, first, "Main", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "True\tSalesBook\tSalesModule",
                "True\tSalesModule",
                "26",
                "438\tSalesModule",
            ]
        );
        assert_eq!(
            sheet_of_slide(document.presentation().slide(second).unwrap())
                .unwrap()
                .cell(0, 0)
                .unwrap()
                .value,
            ibis_doc_model::CellValue::Number(26.)
        );
    }

    #[test]
    fn worksheet_name_assignment_preserves_object_and_formula_references() {
        use ibis_doc_model::{Command, SheetCommand};

        let mut document = Document::new(blank(Kind::Workbook));
        let first = document.presentation().slides[0].id;
        let second = document.ids().new_slide_id();
        let shape = document.ids().new_shape_id();
        document
            .execute(vec![Command::Sheet(SheetCommand::AddSheet {
                index: 1,
                name: "Sales".into(),
                sheet: second,
                shape,
            })])
            .unwrap();
        let baseline = document.undo_len();
        let result = run_workbook_macro(
            &mut document,
            first,
            r#"
Option Explicit
Sub Main()
    Dim data As Worksheet
    Set data = Worksheets("Sales")
    data.Range("A1").Value2 = 17
    Range("A1").Formula = "=Sales!A1*2"
    data.Name = "Sales Data"
    Debug.Print data.Name, Worksheets("Sales Data") Is data, Range("A1").Formula, Range("A1").Value2
    On Error Resume Next
    data.Name = "Sheet1"
    Debug.Print Err.Number
    data.Name = "invalid/name"
    Debug.Print Err.Number
    data.Name = Null
    Debug.Print Err.Number
    ThisWorkbook.Protect Structure:=True
    data.Name = "Blocked"
    Debug.Print Err.Number, data.Name
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "Sales Data\tTrue\t='Sales Data'!A1*2\t34",
                "1004",
                "1004",
                "94",
                "1004\tSales Data"
            ]
        );
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        assert_eq!(
            document
                .presentation()
                .slide(second)
                .unwrap()
                .name
                .as_deref(),
            Some("Sales")
        );
    }

    #[test]
    fn independent_vba_worksheet_resolves_the_workbook_collection_by_index_and_name() {
        let mut presentation = blank(Kind::Workbook);
        let first = presentation.slides[0].id;
        let second = ibis_doc_model::SlideId(first.0 + 400);
        let mut other = presentation.slides[0].clone();
        other.id = second;
        other.name = Some("Sales".into());
        presentation.slides.push(other);
        let mut document = Document::new(presentation);
        let result = run_workbook_macro(
            &mut document,
            first,
            r#"
Option Explicit
Sub Main()
    Dim book As Excel.Workbook
    Dim sheets As Excel.Worksheets
    Dim ws As Excel.Worksheet
    Set book = Application.ActiveWorkbook
    Set sheets = book.Worksheets
    Set ws = sheets("sAlEs")
    Debug.Print sheets.Count, ws.Name, ws.Parent Is ThisWorkbook
    Debug.Print Worksheets(2) Is ws, book.ActiveSheet Is Application.ActiveSheet
    ws.Range("A1") = 17
    On Error Resume Next
    Set ws = sheets.Item("missing")
    Debug.Print Err.Number
    Set ws = sheets.Item(0)
    Debug.Print Err.Number
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            ["2\tSales\tTrue", "True\tTrue", "9", "9"]
        );
        let sheet = sheet_of_slide(document.presentation().slide(second).unwrap()).unwrap();
        assert_eq!(
            sheet.cell(0, 0).unwrap().value,
            ibis_doc_model::CellValue::Number(17.)
        );
        assert_eq!(document.undo_len(), 1);
    }

    #[test]
    fn worksheet_index_tracks_tab_order_including_hidden_sheets() {
        use ibis_doc_model::{Command, SheetCommand};
        let mut document = Document::new(blank(Kind::Workbook));
        let first = document.presentation().slides[0].id;
        let hidden = document.ids().new_slide_id();
        let hidden_shape = document.ids().new_shape_id();
        let third = document.ids().new_slide_id();
        let third_shape = document.ids().new_shape_id();
        document
            .execute(vec![
                Command::Sheet(SheetCommand::AddSheet {
                    index: 1,
                    name: "Hidden".into(),
                    sheet: hidden,
                    shape: hidden_shape,
                }),
                Command::Sheet(SheetCommand::AddSheet {
                    index: 2,
                    name: "Third".into(),
                    sheet: third,
                    shape: third_shape,
                }),
                Command::Sheet(SheetCommand::HideSheet {
                    sheet: hidden,
                    index: 1,
                    hidden: true,
                    shape: hidden_shape,
                }),
            ])
            .unwrap();
        let mut runner = WorkbookMacro::load(
            r#"
Private target As Worksheet
Sub Bind()
    Set target = Worksheets("Third")
End Sub
Sub ReadIndex()
    Dim before As Worksheet, after As Worksheet
    Debug.Print target.Index, VarType(target.Index), Worksheets("Sheet1").Index
    On Error Resume Next
    Set before = target.Previous
    If Err.Number <> 0 Then Debug.Print Err.Number
    On Error GoTo 0
    Set after = target.Next
    If before Is Nothing Then
        Debug.Print "first"
    Else
        Debug.Print before.Name
    End If
    If after Is Nothing Then
        Debug.Print "last"
    Else
        Debug.Print after.Name
    End If
End Sub
"#,
        )
        .unwrap();
        runner.invoke(&mut document, first, "Bind", &[]).unwrap();
        assert_eq!(
            runner
                .invoke(&mut document, first, "ReadIndex", &[])
                .unwrap()
                .immediate_output,
            ["3\t3\t1", "Hidden", "last"]
        );
        document
            .execute(vec![Command::Sheet(SheetCommand::MoveSheet {
                sheet: third,
                to: 0,
            })])
            .unwrap();
        assert_eq!(
            runner
                .invoke(&mut document, first, "ReadIndex", &[])
                .unwrap()
                .immediate_output,
            ["1\t3\t2", "first", "Sheet1"]
        );
    }

    #[test]
    fn hidden_worksheet_references_survive_hiding_writes_undo_and_unhiding() {
        use ibis_doc_model::{Command, SheetCommand};
        let mut document = Document::new(blank(Kind::Workbook));
        let active = document.presentation().slides[0].id;
        let id = document.ids().new_slide_id();
        let shape = document.ids().new_shape_id();
        document.execute(vec![Command::Sheet(SheetCommand::AddSheet {
            index: 1, name: "Ledger".into(), sheet: id, shape,
        })]).unwrap();
        let mut runner = WorkbookMacro::load(r#"
Private held As Worksheet
Sub Bind()
    Set held = Worksheets(2)
End Sub
Sub SelectHidden()
    On Error Resume Next
    held.Activate
    Debug.Print Err.Number, ActiveSheet.Index
    held.Select
    Debug.Print Err.Number
    Err.Clear
    held.Range("A2").Select
    Debug.Print Err.Number, ActiveSheet.Index
End Sub
Sub WriteHidden()
    Worksheets("Ledger").Cells(1, 1).Value2 = 41
    held.Cells(2, 1).Formula = "=A1+1"
    Debug.Print held.Name, held.Visible, Worksheets.Count, held.Range("A2").Value2
End Sub
Sub Status()
    Debug.Print held.Visible, IsEmpty(held.Cells(1, 1).Value2)
End Sub"#).unwrap();
        runner.invoke(&mut document, active, "Bind", &[]).unwrap();
        let visibility = |hidden| Command::Sheet(SheetCommand::HideSheet { sheet: id, index: 1, hidden, shape });
        document.execute(vec![visibility(true)]).unwrap();
        assert_eq!(runner.invoke(&mut document, active, "SelectHidden", &[]).unwrap().immediate_output,
                   ["0\t2", "1004", "0\t2"]);
        assert_eq!(runner.invoke(&mut document, active, "WriteHidden", &[]).unwrap().immediate_output,
                   ["Ledger\t0\t2\t42"]);
        assert!(document.undo());
        assert_eq!(runner.invoke(&mut document, active, "Status", &[]).unwrap().immediate_output, ["0\tTrue"]);
        document.execute(vec![visibility(false)]).unwrap();
        assert_eq!(runner.invoke(&mut document, active, "Status", &[]).unwrap().immediate_output, ["-1\tTrue"]);
    }

    #[test]
    fn calculates_selected_formulas_in_dependency_and_row_major_order() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            include_str!("../../ibis-vba/tests/fixtures/worksheet_calculate_range_parity.bas"),
            "WorksheetCalculateRangeParity",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "single\t3\t2\t30",
                "row-major\t3\t11\t30",
                "dependency\t13\t12\t30\t24",
                "workbook\t130"
            ]
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert!(sheet.cell(0, 1).is_none());
    }

    #[test]
    fn vba_full_calculation_refreshes_cross_sheet_dependencies_and_can_rebuild_the_index() {
        check_cross_sheet_calculation(false);
    }

    #[test]
    fn vba_hidden_worksheet_dependencies_and_calculate_events_survive_full_rebuild() {
        check_cross_sheet_calculation(true);
    }

    #[test]
    fn vba_iteration_properties_control_and_persist_circular_calculation() {
        let opened = ibis_formats::open(ibis_formats::blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub Main()
    Debug.Print VarType(Application.Iteration), VarType(Application.MaxIterations), VarType(Application.MaxChange)
    Range("B1").Formula = "=B1+1"
    Application.MaxIterations = 4
    Application.MaxChange = 0.25
    Application.Iteration = True
    Debug.Print Range("B1").Value2
    On Error Resume Next
    Application.MaxIterations = 32768
    Debug.Print Err.Number
    Err.Clear
    Application.MaxChange = -1
    Debug.Print Err.Number
    Debug.Print Application.Iteration, Application.MaxIterations, Application.MaxChange
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, source, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["11\t3\t5", "4", "1004", "1004", "True\t4\t0.25"]);
        assert!(workbook.undo());
        assert!(!workbook.presentation().workbook.as_deref().unwrap().iterate);
        assert!(workbook.redo());
        let bytes = opened.source
            .save(workbook.presentation(), ibis_formats::SaveOptions::default()).unwrap();
        let reopened = ibis_formats::read(&bytes).unwrap();
        let book = reopened.workbook.as_deref().unwrap();
        assert_eq!((book.iterate, book.max_iterations, book.max_change.0), (true, 4, 0.25));
    }

    #[test]
    fn vba_precision_as_displayed_rounds_hidden_sheet_values_and_undo_restores_them() {
        let opened = ibis_formats::open(ibis_formats::blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub Seed()
    Worksheets.Add(After:=Worksheets(1)).Name = "Ledger"
    With Worksheets("Ledger")
        .Range("A1").NumberFormat = "0.00"
        .Range("A1").Value2 = 12.3456
        .Visible = xlSheetVeryHidden
    End With
    Worksheets(1).Range("A1").Formula = "=Ledger!A1*10"
End Sub
Sub Toggle()
    Debug.Print ThisWorkbook.PrecisionAsDisplayed
    ThisWorkbook.PrecisionAsDisplayed = True
    Debug.Print ThisWorkbook.PrecisionAsDisplayed, Worksheets("Ledger").Range("A1").Value2
End Sub
"#;
        run_workbook_macro(&mut workbook, sheet, source, "Seed", &[]).unwrap();
        let result = run_workbook_macro(&mut workbook, sheet, source, "Toggle", &[]).unwrap();
        assert_eq!(result.immediate_output, ["False", "True\t12.35"]);
        let value = |workbook: &Document| sheet_of_slide(workbook.presentation().slide(sheet).unwrap())
            .unwrap().cell(0, 0).unwrap().value.clone();
        assert_eq!(value(&workbook), ibis_doc_model::sheet::CellValue::Number(123.5));
        assert!(workbook.undo());
        assert_eq!(value(&workbook), ibis_doc_model::sheet::CellValue::Number(12.3456 * 10.));
        assert!(workbook.redo());
        let bytes = opened.source
            .save(workbook.presentation(), ibis_formats::SaveOptions::default()).unwrap();
        let reopened = ibis_formats::read(&bytes).unwrap();
        let book = reopened.workbook.as_deref().unwrap();
        assert!(!book.full_precision);
        assert_eq!(book.sheets[1].hidden.as_ref().unwrap().cell(0, 0).unwrap().value,
            ibis_doc_model::sheet::CellValue::Number(12.35));
    }

    #[test]
    fn vba_hidden_worksheet_data_table_refreshes_in_automatic_and_manual_modes() {
        use ibis_doc_model::sheet::CellValue;
        use ibis_doc_model::{Command, SheetCommand};

        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let other = document.ids().new_slide_id();
        let shape = document.ids().new_shape_id();
        document.execute(vec![Command::Sheet(SheetCommand::AddSheet {
            index: 1, name: "Other".into(), sheet: other, shape,
        })]).unwrap();
        let run = |document: &mut Document, body: &str| {
            let source = format!("Sub Main()\n{body}\nEnd Sub");
            run_workbook_macro(document, sheet, &source, "Main", &[]).unwrap();
        };
        run(&mut document, r#"
With Worksheets("Other")
    .Range("F1").Value2 = 0
    .Range("B3").Formula = "=F1*2"
    .Range("A4").Value2 = 3
End With
Worksheets(1).Range("A1").Formula = "=Other!B4*10"
"#);
        run(&mut document, r#"
With Worksheets("Other")
    .Range("A3:B4").Table ColumnInput:=.Range("F1")
End With
"#);
        let read = |document: &Document, row, column| {
            ibis_doc_model::sheet_calc::worksheet_by_id(document.presentation(), other)
                .unwrap().cell(row, column).unwrap().value.clone()
        };
        let dependent = |document: &Document| {
            sheet_of_slide(document.presentation().slide(sheet).unwrap())
                .unwrap().cell(0, 0).unwrap().value.clone()
        };
        assert_eq!(dependent(&document), CellValue::Number(60.0));
        assert_eq!(read(&document, 3, 1), CellValue::Number(6.0));
        run(&mut document, r#"Worksheets("Other").Visible = xlSheetVeryHidden"#);
        assert!(document.presentation().slide(other).is_none());
        let address = r#"
Sub Inspect()
    With Worksheets("Other")
        Debug.Print .Range("A3:B4").Address(External:=True)
        On Error Resume Next
        .Range("D3,E4").Table ColumnInput:=.Range("F1")
        Debug.Print Err.Number
        Err.Clear
        .Range("A3:B4").Table ColumnInput:=.Range("F1:F2")
        Debug.Print Err.Number
    End With
End Sub
"#;
        let trace = run_workbook_macro(&mut document, sheet, address, "Inspect", &[]).unwrap();
        assert_eq!(trace.immediate_output, ["[Book1]Other!$A$3:$B$4", "1004", "1004"]);
        run(&mut document, r#"Worksheets("Other").Range("A4").Value2 = 4"#);
        assert_eq!(read(&document, 3, 1), CellValue::Number(8.0));
        assert_eq!(dependent(&document), CellValue::Number(80.0));
        assert!(document.undo());
        assert_eq!(read(&document, 3, 1), CellValue::Number(6.0));
        assert_eq!(dependent(&document), CellValue::Number(60.0));

        run(&mut document, "Application.Calculation = xlCalculationManual");
        for (input, operation) in [
            (4, r#"Worksheets("Other").Calculate"#),
            (5, "Application.Calculate"),
            (6, "Application.CalculateFullRebuild"),
            (7, "Application.Calculation = xlCalculationAutomatic"),
        ] {
            run(&mut document, &format!(r#"Worksheets("Other").Range("A4").Value2 = {input}"#));
            assert_eq!(read(&document, 3, 1), CellValue::Number(f64::from(input - 1) * 2.0));
            run(&mut document, operation);
            assert_eq!(read(&document, 3, 1), CellValue::Number(f64::from(input) * 2.0));
            assert_eq!(dependent(&document), CellValue::Number(f64::from(input) * 20.0));
            assert_eq!(read(&document, 0, 5), CellValue::Number(0.0));
        }
    }

    fn check_cross_sheet_calculation(hidden: bool) {
        use super::{WorkbookEventRuntime, WorkbookExecution};

        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let other = document.ids().new_slide_id();
        let shape = document.ids().new_shape_id();
        document
            .execute(vec![ibis_doc_model::Command::Sheet(
                ibis_doc_model::SheetCommand::AddSheet {
                    index: 1,
                    name: "Other".into(),
                    sheet: other,
                    shape,
                },
            )])
            .unwrap();
        if hidden {
            document.execute(vec![ibis_doc_model::Command::Sheet(
                ibis_doc_model::SheetCommand::HideSheet { sheet: other, index: 1, hidden: true, shape },
            )]).unwrap();
        }
        let source = r#"
Sub Seed()
    Application.Calculation = xlCalculationManual
    Range("A1").Value2 = 2
    Worksheets("Other").Range("B1").Formula = "=Sheet1!A1*10"
    Range("A1").Value2 = 3
End Sub
Sub Full()
    Debug.Print Worksheets("Other").Range("B1").Value2
    Application.CalculateFull
    Debug.Print Worksheets("Other").Range("B1").Value2
End Sub
Sub Rebuild()
    On Error Resume Next
    Application.CalculateFullRebuild 1
    Debug.Print Err.Number
    On Error GoTo 0
    Range("A1").Value2 = 4
    Debug.Print Worksheets("Other").Range("B1").Value2
    CalculateFullRebuild
    Debug.Print Worksheets("Other").Range("B1").Value2
End Sub
Sub RangeCalculation()
    Range("A1").Value2 = 5
    Debug.Print Worksheets("Other").Range("B1").Value2
    Worksheets("Other").Range("B1").Calculate
    Debug.Print Worksheets("Other").Range("B1").Value2
    Range("A1").Value2 = 6
    Worksheets("Other").Range("B1").CalculateRowMajorOrder
    Debug.Print Worksheets("Other").Range("B1").Value2
End Sub
"#;
        run_workbook_macro(&mut document, worksheet, source, "Seed", &[]).unwrap();
        let index = |document: &Document| {
            document
                .presentation()
                .workbook
                .as_ref()
                .unwrap()
                .calc_index
                .0
                .clone()
        };
        let before = index(&document);
        let mut runner = WorkbookMacro::load(source).unwrap();
        let mut handlers = std::collections::BTreeMap::from([
            (
                worksheet,
                WorkbookMacro::load("Sub Worksheet_Calculate()\nDebug.Print \"first\"\nEnd Sub")
                    .unwrap(),
            ),
            (
                other,
                WorkbookMacro::load("Sub Worksheet_Calculate()\nDebug.Print \"other\"\nEnd Sub")
                    .unwrap(),
            ),
        ]);
        let mut runtime = WorkbookEventRuntime::default();
        let full = runtime
            .dispatch(
                &mut document,
                worksheet,
                WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure: "Full",
                    form: None,
                    arguments: &mut [],
                },
                &mut handlers,
                None,
                &mut true,
            )
            .unwrap();
        assert_eq!(full.immediate_output, ["20", "first", "other", "30"]);
        assert!(std::sync::Arc::ptr_eq(&before, &index(&document)));

        let baseline = document.undo_len();
        let rebuild = runtime
            .dispatch(
                &mut document,
                worksheet,
                WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure: "Rebuild",
                    form: None,
                    arguments: &mut [],
                },
                &mut handlers,
                None,
                &mut true,
            )
            .unwrap();
        assert_eq!(
            rebuild.immediate_output,
            ["450", "30", "first", "other", "40"]
        );
        assert!(!std::sync::Arc::ptr_eq(&before, &index(&document)));
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        assert!(std::sync::Arc::ptr_eq(&before, &index(&document)));
        let range = runtime
            .dispatch(
                &mut document,
                worksheet,
                WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure: "RangeCalculation",
                    form: None,
                    arguments: &mut [],
                },
                &mut handlers,
                None,
                &mut true,
            )
            .unwrap();
        assert_eq!(range.immediate_output, ["30", "other", "50", "other", "60"]);
    }

    #[test]
    fn calls_worksheet_aggregates_with_ranges_arrays_and_named_arguments() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(&mut document, worksheet, r#"
Option Explicit
Sub Main()
    Dim wf As Excel.WorksheetFunction
    Dim items As Variant
    Set wf = Application.WorksheetFunction
    Range("A1").Value2 = 4
    Range("A2").Value2 = True
    Range("A3").Value2 = "word"
    Range("A10").Value2 = 2
    items = Array("99", False, 7)
    Debug.Print TypeName(wf), VarType(wf.Sum(1))
    Debug.Print wf.Sum(Arg3:=items, Arg1:=Range("A:A"), Arg2:=True), Application.Sum(Range("A:A"), "3")
    Debug.Print wf.Average(Range("A1,A10")), wf.Min(items), wf.Max(Range("A:A")), wf.Count(Range("A:A")), wf.CountA(Range("A:A"))
    Range("A4").Formula = "=1/0"
    Debug.Print IsError(Application.Sum(Range("A1:A4"))), CLng(Application.Sum(Range("A1:A4")))
    On Error Resume Next
    wf.Sum Range("A1:A4")
    Debug.Print Err.Number
    Err.Clear
    wf.Sum
    Debug.Print Err.Number
End Sub
"#, "Main", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "WorksheetFunction\t5",
                "14\t9",
                "3\t7\t4\t2\t4",
                "True\t2007",
                "1004",
                "449",
            ]
        );
    }

    #[test]
    fn vba_resolves_workbook_library_constants_with_qualified_names() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Const SelectedMode As Long = Excel.xlCalculationManual
Sub Main()
    Dim xlCalculationManual As Long
    xlCalculationManual = 25
    Application.Calculation = SelectedMode
    Debug.Print Application.Calculation, xlCalculationManual, Excel.xlCalculationManual
    Debug.Print CVErr(Excel.xlErrNA), CLng(MSForms.fmSpecialEffectRaised)
    On Error Resume Next
    Debug.Print Excel.xlCalculationManual(1)
    Debug.Print Err.Number
    ShadowLibrary
End Sub

Sub WrongLibrary()
    Debug.Print MSForms.xlCalculationManual
End Sub

Private Sub ShadowLibrary()
    Dim Excel As Range
    Set Excel = Range("A1")
    Excel.Value2 = 123
    Debug.Print Excel.Value2
    On Error Resume Next
    Debug.Print Excel.xlCalculationManual
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut document, worksheet, source, "Main", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["-4135\t25\t-4135", "Error 2042\t1", "450", "123", "438"]
        );
        assert!(matches!(
            run_workbook_macro(&mut document, worksheet, source, "WrongLibrary", &[]),
            Err(WorkbookMacroError::Runtime(error)) if error.number == 35
        ));
        assert!(matches!(
            WorkbookMacro::load("Const Invalid = Excel.fmSpecialEffectRaised"),
            Err(WorkbookMacroError::Source(_))
        ));
    }

    #[test]
    fn vba_adds_worksheets_and_dispatches_new_sheet_before_returning() {
        use super::{WorkbookEventRuntime, WorkbookExecution};
        use std::collections::BTreeMap;

        let mut document = Document::new(blank(Kind::Workbook));
        let original = document.presentation().slides[0].id;
        let mut runtime = WorkbookEventRuntime::default();
        let mut runner = WorkbookMacro::load(
            r#"
Sub Main()
    Dim added As Worksheet
    Set added = ThisWorkbook.Worksheets.Add(Count:=2, Type:=Excel.xlWorksheet, After:=Worksheets(1))
    Debug.Print Worksheets.Count, added Is ActiveSheet, added.Range("A1").Value2
    Application.EnableEvents = False
    Set added = Worksheets.Add
    Debug.Print Worksheets(2).Name, added.Name, IsEmpty(added.Range("A1").Value2)
End Sub

Sub Fail()
    Worksheets.Add
    Err.Raise 5
End Sub

Sub Invalid()
    On Error Resume Next
    Worksheets.Add Before:=Worksheets(1), After:=Worksheets(1)
    Debug.Print Err.Number
    Err.Clear
    Worksheets.Add Count:=0
    Debug.Print Err.Number
    Err.Clear
    ThisWorkbook.Protect Structure:=True
    Worksheets.Add
    Debug.Print Err.Number
    ThisWorkbook.Unprotect
End Sub

Sub OverLimit()
    Worksheets.Add Count:=256
End Sub
"#,
        )
        .unwrap();
        let mut workbook = WorkbookMacro::load(
            r#"
Private Sub Workbook_NewSheet(ByVal Sh As Object)
    Debug.Print "new", Sh.Name
    Sh.Range("A1").Value2 = 42
End Sub
"#,
        )
        .unwrap();
        let mut enabled = true;
        let mut dispatch =
            |document: &mut Document, runtime: &mut WorkbookEventRuntime, procedure| {
                runtime.dispatch(
                    document,
                    original,
                    WorkbookExecution::Procedure {
                        runner: &mut runner,
                        procedure,
                        form: None,
                        arguments: &mut [],
                    },
                    &mut BTreeMap::new(),
                    Some(&mut workbook),
                    &mut enabled,
                )
            };
        assert!(dispatch(&mut document, &mut runtime, "Fail").is_err());
        assert_eq!(document.presentation().slides.len(), 1);
        let baseline = document.undo_len();
        let result = dispatch(&mut document, &mut runtime, "Main").unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "new\tSheet2",
                "new\tSheet3",
                "3\tTrue\t42",
                "Sheet4\tSheet4\tTrue"
            ]
        );
        assert_eq!(document.undo_len(), baseline + 1);
        assert_eq!(document.presentation().slides.len(), 4);
        let result = dispatch(&mut document, &mut runtime, "Invalid").unwrap();
        assert_eq!(result.immediate_output, ["1004", "1004", "1004"]);
        assert!(matches!(
            dispatch(&mut document, &mut runtime, "OverLimit"),
            Err(WorkbookMacroError::Runtime(error)) if error.number == 28
        ));
        assert_eq!(document.presentation().slides.len(), 4);
        assert!(document.undo());
        assert!(document.undo());
        assert_eq!(document.presentation().slides.len(), 1);
    }

    #[test]
    fn vba_deletes_worksheets_after_callbacks_and_preserves_undo() {
        use super::{WorkbookEventRuntime, WorkbookExecution};
        use std::collections::BTreeMap;

        let mut document = Document::new(blank(Kind::Workbook));
        let first = document.presentation().slides[0].id;
        run_workbook_macro(
            &mut document,
            first,
            "Sub Setup()\nWorksheets.Add After:=Worksheets(1), Count:=2\nEnd Sub",
            "Setup",
            &[],
        )
        .unwrap();
        let deleted = document.presentation().slides[1].id;
        let replacement = document.presentation().slides[2].id;
        let mut runner = WorkbookMacro::load(
            r#"
Sub Main()
    Dim removed As Worksheet
    Set removed = Worksheets(2)
    removed.Activate
    On Error Resume Next
    removed.Delete
    Debug.Print Err.Number, Worksheets.Count
    Err.Clear
    Application.DisplayAlerts = False
    ThisWorkbook.Protect Structure:=True
    removed.Delete
    Debug.Print Err.Number, Worksheets.Count
    Err.Clear
    ThisWorkbook.Unprotect
    On Error GoTo 0
    Debug.Print removed.Delete
    Debug.Print ActiveSheet.Name, Worksheets.Count, Application.EnableEvents
    ActiveSheet.Delete
    On Error Resume Next
    ActiveSheet.Delete
    Debug.Print Err.Number, ActiveSheet.Name, Worksheets.Count
End Sub

Sub AlertState()
    Debug.Print Application.DisplayAlerts
End Sub
"#,
        )
        .unwrap();
        let mut sheets = BTreeMap::from([(
            deleted,
            WorkbookMacro::load(
                r#"
Private Sub Worksheet_BeforeDelete()
    Debug.Print "sheet", Me.Name
    On Error Resume Next
    Me.Delete
    Debug.Print Err.Number
    Err.Clear
End Sub
"#,
            )
            .unwrap(),
        )]);
        let mut workbook = WorkbookMacro::load(
            r#"
Private Sub Workbook_SheetBeforeDelete(ByVal Sh As Object)
    Debug.Print "book", Sh.Name, Worksheets.Count
    Worksheets(1).Range("A1").Value2 = 42
    Application.EnableEvents = False
End Sub
"#,
        )
        .unwrap();
        let mut runtime = WorkbookEventRuntime::default();
        let mut enabled = true;
        let mut dispatch = |document: &mut Document, procedure| {
            runtime.dispatch(
                document,
                first,
                WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure,
                    form: None,
                    arguments: &mut [],
                },
                &mut sheets,
                Some(&mut workbook),
                &mut enabled,
            )
        };
        let baseline = document.undo_len();
        let result = dispatch(&mut document, "Main").unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "1004\t3",
                "1004\t3",
                "True",
                "sheet\tSheet2",
                "1004",
                "book\tSheet2\t3",
                "Sheet3\t2\tFalse",
                "1004\tSheet1\t1",
            ]
        );
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.presentation().slide(deleted).is_none());
        assert!(document.presentation().slide(replacement).is_none());
        let result = dispatch(&mut document, "AlertState").unwrap();
        assert_eq!(result.immediate_output, ["True"]);
        assert!(document.undo());
        assert!(document.presentation().slide(deleted).is_some());
        assert!(document.presentation().slide(replacement).is_some());
        let result = run_workbook_macro(
            &mut document,
            first,
            "Sub ReadCell()\nDebug.Print IsEmpty(Range(\"A1\").Value2)\nEnd Sub",
            "ReadCell",
            &[],
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["True"]);
    }

    #[test]
    fn vba_moves_worksheets_in_both_directions_and_preserves_object_identity() {
        let mut document = Document::new(blank(Kind::Workbook));
        let original = document.presentation().slides[0].id;
        let source = include_str!("../../ibis-vba/tests/fixtures/worksheet_structure_parity.bas");
        let result = run_workbook_macro(
            &mut document,
            original,
            source,
            "WorksheetStructureParity",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "added\t3\t3\t1\tTrue",
                "before\t1\t2\t3",
                "after\t1\t2\t3",
                "identity\tTrue\t17"
            ]
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        assert_eq!(document.presentation().slides.len(), 1);
        assert_eq!(document.presentation().slides[0].id, original);
    }

    #[test]
    fn vba_worksheet_functions_use_excel_rounding_and_ranked_values() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Option Explicit
Sub Check()
    Dim wf As WorksheetFunction
    Set wf = Application.WorksheetFunction
    Debug.Print Round(2.5, 0), wf.Round(Arg2:=0, Arg1:=2.5), wf.Round(-2.5, 0)
    Debug.Print wf.RoundUp(-12.1, 0), wf.RoundDown(-12.9, 0), wf.Round(145, -1)
    Range("A1:D1").Value2 = Array(5, 12, "skip", 7)
    Debug.Print wf.Median(Range("A1:D1")), wf.Large(Range("A1:D1"), 2), wf.Small(Array(9, 5, 2), 3)
    Debug.Print IsError(Application.Small(Array(1), 2))
    On Error Resume Next
    wf.Small Array(1), 2
    Debug.Print Err.Number
    Err.Clear
    wf.Round 1.2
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
                "2\t3\t-3",
                "-13\t-12\t150",
                "7\t7\t9",
                "True",
                "1004",
                "449"
            ]
        );
    }

    #[test]
    fn vba_worksheet_index_returns_matrix_slices_and_range_references() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Option Explicit
Sub Check()
    Dim wf As WorksheetFunction, found As Range
    Dim values(-1 To 0, 3 To 4) As Variant, row As Variant, col As Variant
    Set wf = Application.WorksheetFunction
    values(-1, 3) = 5
    values(-1, 4) = 12
    values(0, 3) = "value"
    values(0, 4) = True
    row = wf.Index(values, 2, 0)
    col = wf.Index(Arg1:=values, Arg3:=2)
    Debug.Print LBound(row, 1), UBound(row, 2), row(1, 1), row(1, 2)
    Debug.Print UBound(col, 1), LBound(col, 2), col(1, 1), col(2, 1)
    Range("A1:B2").Value2 = values
    Debug.Print wf.Index(Range("B1:B2"), 2)
    Range("D1:D2").Value2 = col
    Set found = wf.Index(Arg4:=2, Arg1:=Union(Range("A1:A2"), Range("D1:D2")), Arg3:=1)
    Debug.Print found.Address, found.Cells(2, 1).Value2
    Debug.Print IsError(Application.Index(values, 3, 1))
    On Error Resume Next
    wf.Index values, 3, 1
    Debug.Print Err.Number
    Err.Clear
    wf.Index values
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
                "1\t2\tvalue\tTrue",
                "2\t1\t12\tTrue",
                "True",
                "$D$1:$D$2\tTrue",
                "True",
                "1004",
                "449"
            ]
        );
    }

    #[test]
    fn worksheet_lookups_preserve_vba_matrix_axes_and_return_scalar_types() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Option Explicit
Sub Main()
    Dim wf As Excel.WorksheetFunction
    Dim entries(-2 To -1, 4 To 5) As Variant
    Set wf = Application.WorksheetFunction
    entries(-2, 4) = 12
    entries(-1, 4) = 20
    entries(-2, 5) = "red"
    entries(-1, 5) = True
    Debug.Print wf.VLookup(Arg4:=False, Arg2:=entries, Arg1:=12, Arg3:=2)
    Debug.Print wf.HLookup("red", entries, 2, False), VarType(wf.HLookup("red", entries, 2, False))
    Debug.Print wf.Match("a*", Array("aa", "ab", "cd"), 0)
    Debug.Print wf.Lookup(15, Array(10, 20), Array("first", "second"))
    Range("A1:B2").Value2 = entries
    Debug.Print wf.VLookup(12, Range("A1:B2"), 2, False)
    Debug.Print IsError(Application.VLookup(100, entries, 2, False))
    On Error Resume Next
    wf.VLookup 100, entries, 2, False
    Debug.Print Err.Number
    Err.Clear
    wf.VLookup Arg1:=12, Arg2:=entries, Arg4:=False
    Debug.Print Err.Number
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "red", "True\t11", "1", "first", "red", "True", "1004", "449"
            ]
        );
    }

    #[test]
    fn vba_worksheet_text_searches_are_distinct_from_range_find() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Option Explicit
Sub Main()
    Dim wf As Excel.WorksheetFunction
    Dim found As Excel.Range
    Set wf = Application.WorksheetFunction
    Range("A1").Value2 = "x東京 Tokyo tokyo ?"
    Debug.Print wf.Find(Arg2:=Range("A1").Value2, Arg1:="Tokyo")
    Debug.Print wf.Search("TOK?O", Range("A1").Value2, 6)
    Debug.Print wf.Search("~?", Range("A1").Value2)
    Debug.Print VarType(wf.Find("Tokyo", Range("A1").Value2))
    Set found = Range("A1:A3").Find(What:="東京")
    Debug.Print found.Address
    Debug.Print IsError(Application.Search("missing", "example"))
    On Error Resume Next
    Debug.Print wf.Find("tokyo", "Tokyo")
    Debug.Print Err.Number
    Err.Clear
    Debug.Print wf.Search("T", "Tokyo", 0)
    Debug.Print Err.Number
    Err.Clear
    Debug.Print wf.Search(Arg1:="T", Arg3:=2)
    Debug.Print Err.Number
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            ["5", "11", "17", "5", "$A$1", "True", "1004", "1004", "449"]
        );
    }

    #[test]
    fn calls_worksheet_conditional_aggregates_with_named_ranges_and_criteria() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(&mut document, worksheet, r#"
Option Explicit
Sub Main()
    Dim wf As Excel.WorksheetFunction
    Set wf = WorksheetFunction
    Range("A1").Value2 = "Tokyo"
    Range("A2").Value2 = "Taipei"
    Range("A3").Value2 = "Osaka"
    Range("B1").Value2 = 10
    Range("B2").Value2 = 25
    Range("B3").Value2 = 20
    Range("C1").Value2 = "T*"
    Debug.Print wf.CountIf(Arg2:=Range("C1"), Arg1:=Range("A1:A3"))
    Debug.Print wf.SumIf(Range("A1:A3"), "T*", Range("B1")), wf.AverageIf(Range("A1:A3"), "T*", Range("B1"))
    Debug.Print wf.CountIfs(Range("A1:A3"), "T*", Range("B1:B3"), ">10")
    Debug.Print wf.SumIfs(Range("B1:B3"), Range("A1:A3"), "T*", Range("B1:B3"), ">10")
    Debug.Print wf.AverageIfs(Range("B1:B3"), Range("A1:A3"), "T*")
    Debug.Print IsError(Application.AverageIf(Range("A1:A3"), "missing", Range("B1")))
    On Error Resume Next
    wf.SumIf Arg1:=Range("A1:A3"), Arg3:=Range("B1")
    Debug.Print Err.Number
    Err.Clear
    wf.CountIf 123, "T*"
    Debug.Print Err.Number
    Err.Clear
    wf.CountIfs Range("A1:A3"), "T*", Range("B1:B3")
    Debug.Print Err.Number
End Sub
"#, "Main", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "2", "35\t17.5", "1", "25", "17.5", "True", "449", "13", "450"
            ]
        );
    }

    #[test]
    fn vba_clear_comments_preserves_unrelated_annotations_and_cells() {
        use ibis_doc_model::{Command, SheetCommand, sheet::{SheetComment, ThreadedComment}};

        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let mut seed = Vec::new();
        for (column, label) in [(0, "drop"), (1, "keep")] {
            seed.push(Command::Sheet(SheetCommand::SetComment {
                sheet: worksheet,
                row: 0,
                column,
                comment: Some(SheetComment {
                    text: label.into(),
                    ..Default::default()
                }),
            }));
            seed.push(Command::Sheet(SheetCommand::SetThreadedComment {
                sheet: worksheet,
                row: 1,
                column,
                thread: Some(ThreadedComment {
                    id: label.into(),
                    ..Default::default()
                }),
            }));
        }
        document.execute(seed).unwrap();
        let baseline = document.undo_len();
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Sub Main()
    Range("A1").Formula = "=2+3"
    Range("A1").NumberFormat = "0.00"
    On Error Resume Next
    Range("B1").ClearComments 1
    Debug.Print Err.Number
    On Error GoTo 0
    Range("A1,A2").ClearComments
    Debug.Print Range("A1").Value2, Range("A1").NumberFormat
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["450", "5\t0.00"]);
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(sheet.comments.len(), 1);
        assert_eq!(sheet.comments[0].text, "keep");
        assert_eq!(sheet.threads.len(), 1);
        assert_eq!(sheet.threads[0].id, "keep");
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(sheet.comments.len(), 2);
        assert_eq!(sheet.threads.len(), 2);
    }

    #[test]
    fn clear_applies_all_cell_changes_together_and_rolls_back_on_errors() {
        use ibis_doc_model::{
            Command, SheetCommand, Validation,
            sheet::{CfKind, CfRule, ConditionalFormat, Hyperlink, SheetComment, ThreadedComment},
        };
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let both = super::corners(0, 0, 1, 0);
        let points = vec![both];
        let opaque = super::corners(0, 2, 1, 2);
        document
            .execute(vec![
                Command::Sheet(SheetCommand::SetHyperlink {
                    sheet: worksheet,
                    range: both,
                    link: Some(Hyperlink {
                        range: both,
                        location: Some("Sheet1!F1".into()),
                        target: None,
                        tooltip: None,
                        display: None,
                    }),
                }),
                Command::Sheet(SheetCommand::SetComment {
                    sheet: worksheet,
                    row: 0,
                    column: 0,
                    comment: Some(SheetComment {
                        text: "legacy note".into(),
                        ..Default::default()
                    }),
                }),
                Command::Sheet(SheetCommand::SetThreadedComment {
                    sheet: worksheet,
                    row: 0,
                    column: 0,
                    thread: Some(ThreadedComment {
                        id: "test-thread".into(),
                        ..Default::default()
                    }),
                }),
                Command::Sheet(SheetCommand::SetValidation {
                    sheet: worksheet,
                    ranges: points,
                    rule: Some(Validation {
                        kind: "whole".into(),
                        formula1: Some("1".into()),
                        ..Default::default()
                    }),
                }),
                Command::Sheet(SheetCommand::AddConditional {
                    sheet: worksheet,
                    format: ConditionalFormat {
                        ranges: vec![opaque],
                        rules: vec![CfRule {
                            kind: CfKind::Other,
                            priority: 1,
                            stop: false,
                            style: None,
                        }],
                        ..Default::default()
                    },
                }),
            ])
            .unwrap();
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Sub Main()
    Range("A1:A2").Value2 = 5
    Range("A1").NumberFormat = "0.00"
    Range("C1").Value2 = 23
    Range("C1").NumberFormat = "0.00"
    Range("A1").Clear
    Debug.Print IsEmpty(Range("A1").Value2), Range("A1").NumberFormat, Range("A2").Value2
    On Error Resume Next
    Range("C1").Clear
    Debug.Print Err.Number, Range("C1").Value2, Range("C1").NumberFormat
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            ["True\tGeneral\t5", "1004\t23\t0.00"]
        );
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        let neighbor = super::corners(1, 0, 1, 0);
        assert_eq!(sheet.hyperlinks[0].range, neighbor);
        assert_eq!(sheet.validations[0].ranges, [neighbor]);
        assert!(sheet.comments.is_empty());
        assert!(sheet.threads.is_empty());
        assert_eq!(sheet.conditional[0].ranges, [opaque]);
        assert_eq!(document.undo_len(), 2);
        assert!(document.undo());
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(sheet.hyperlinks[0].range, both);
        assert_eq!(sheet.validations[0].ranges, [both]);
        assert_eq!(sheet.comments.len(), 1);
        assert_eq!(sheet.threads.len(), 1);
    }

    #[test]
    fn clear_formats_rebases_surviving_conditional_rules_and_preserves_cell_values() {
        use ibis_doc_model::{
            Command, SheetCommand,
            sheet::{CfKind, CfRule, ConditionalFormat},
        };
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let applies = super::corners(0, 0, 2, 1);
        let format = ConditionalFormat {
            ranges: vec![applies],
            rules: vec![CfRule {
                kind: CfKind::Expression("A1>$C$1".into()),
                priority: 1,
                stop: false,
                style: None,
            }],
            ..Default::default()
        };
        document
            .execute(vec![Command::Sheet(SheetCommand::AddConditional {
                sheet: worksheet,
                format,
            })])
            .unwrap();
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Sub Main()
    Range("A1").Value2 = 42
    Range("A1").NumberFormat = "0.00"
    Range("A1:B1").ClearFormats
    Debug.Print Range("A1").Value2, Range("A1").NumberFormat
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["42\tGeneral"]);
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(sheet.conditional[0].ranges, [super::corners(1, 0, 2, 1)]);
        assert_eq!(
            sheet.conditional[0].rules[0].kind,
            CfKind::Expression("A2>$C$1".into())
        );
        assert!(document.undo());
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(sheet.conditional[0].ranges, [applies]);
        assert_eq!(
            sheet.conditional[0].rules[0].kind,
            CfKind::Expression("A1>$C$1".into())
        );
    }

    #[test]
    fn clears_sparse_full_columns_without_affecting_other_cells_or_styles() {
        let workbook =
            ibis_formats::open(ibis_formats::blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Sub Main()
    Range("B2").Formula = "=2+3"
    Range("B2").NumberFormat = "0.00"
    Range("B20000").Value = "far"
    Range("C20000").Value = "keep"
    Range("B:B,D10:D20").ClearContents
    Debug.Print IsEmpty(Range("B2").Value), IsEmpty(Range("B20000").Value)
    Debug.Print Range("B2").NumberFormat, Range("C20000").Value
    Columns(6).ClearContents
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["True\tTrue", "0.00\tkeep"]);
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        assert_eq!(document.undo_len(), 0);
    }

    #[test]
    fn clears_range_notes_and_hyperlinks_without_changing_values_or_other_areas() {
        use ibis_doc_model::{
            CellEdit, CellInput, Command, SheetCommand,
            sheet::{Hyperlink, SheetComment},
        };
        let workbook =
            ibis_formats::open(ibis_formats::blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let worksheet = document.presentation().slides[0].id;
        let range = super::corners(0, 0, 2, 2);
        document
            .execute(vec![
                Command::Sheet(SheetCommand::SetCells {
                    sheet: worksheet,
                    edits: vec![CellEdit {
                        row: 1,
                        column: 1,
                        input: CellInput::Formula("2+3".into()),
                    }],
                }),
                Command::Sheet(SheetCommand::SetHyperlink {
                    sheet: worksheet,
                    range,
                    link: Some(Hyperlink {
                        range,
                        location: Some("Sheet1!F7".into()),
                        target: None,
                        tooltip: None,
                        display: None,
                    }),
                }),
                Command::Sheet(SheetCommand::SetComment {
                    sheet: worksheet,
                    row: 10,
                    column: 0,
                    comment: Some(SheetComment {
                        text: "remove".into(),
                        ..Default::default()
                    }),
                }),
                Command::Sheet(SheetCommand::SetComment {
                    sheet: worksheet,
                    row: 10,
                    column: 1,
                    comment: Some(SheetComment {
                        text: "keep".into(),
                        ..Default::default()
                    }),
                }),
            ])
            .unwrap();
        let baseline = document.undo_len();
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Sub Main()
    Range("A:A,C:C").ClearNotes
    Range("A1,B2").ClearHyperlinks
    On Error Resume Next
    Range("B2").ClearContents 1
    Debug.Print Err.Number
    Err.Clear
    Range("B2").Areas.ClearFormats
    Debug.Print Err.Number
    Debug.Print Range("B2").Value2, Range("B2").Formula
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["450", "438", "5\t=2+3"]);
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(sheet.comments.len(), 1);
        assert_eq!(sheet.comments[0].text, "keep");
        for row in 0..3 {
            for col in 0..3 {
                assert_eq!(
                    sheet
                        .hyperlinks
                        .iter()
                        .any(|link| link.range.contains_cell(row, col)),
                    !matches!((row, col), (0, 0) | (1, 1))
                );
            }
        }
        let saved = workbook
            .source
            .save(
                document.presentation(),
                ibis_formats::SaveOptions::default(),
            )
            .unwrap();
        let reopened = ibis_formats::open(saved).unwrap();
        let saved_sheet = sheet_of_slide(&reopened.presentation.slides[0]).unwrap();
        assert_eq!(saved_sheet.hyperlinks, sheet.hyperlinks);
        assert_eq!(
            saved_sheet
                .comments
                .iter()
                .map(|note| note.text.as_str())
                .collect::<Vec<_>>(),
            ["keep"]
        );
        assert_eq!(saved_sheet.cell(1, 1).unwrap().value, CellValue::Number(5.));
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(sheet.hyperlinks.len(), 1);
        assert_eq!(sheet.hyperlinks[0].range, range);
        assert_eq!(sheet.comments.len(), 2);
    }

    #[test]
    fn workbook_builtin_errors_follow_the_editor_language_and_preserve_custom_text() {
        use crate::shell::i18n::{Language, language};
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Sub Main()
    Dim result As Integer
    On Error Resume Next
    result = CInt(40000)
    Debug.Print Err.Number, Err.Description
    Err.Raise 13, "custom", "exact custom description"
    Debug.Print Err.Number, Err.Description
    Debug.Print Error$(9)
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        let expected = match language() {
            Language::Japanese => [
                "6\tオーバーフローしました。",
                "13\texact custom description",
                "インデックスが有効範囲にありません。",
            ],
            _ => [
                "6\tOverflow",
                "13\texact custom description",
                "Subscript out of range",
            ],
        };
        assert_eq!(result.immediate_output, expected);
        assert_eq!(super::localized_vba_error(Language::Japanese, 1004), None);
        assert_eq!(super::localized_vba_error(Language::English, 6), None);
        if let Some(path) = std::env::var_os("IBIS_VBA_JAPANESE_ERRORS_EXCEL_RESULT") {
            use ibis_doc_model::CellValue;
            let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
            let sheet = sheet_of_slide(&workbook.presentation.slides[0]).unwrap();
            for row in 0..20 {
                let CellValue::Number(code) = sheet.cell(row, 0).unwrap().value else {
                    panic!("missing Excel error number at row {}", row + 1);
                };
                let text = super::localized_vba_error(Language::Japanese, code as i32).unwrap();
                assert_eq!(sheet.cell(row, 1).unwrap().value, CellValue::Text(text.into()));
            }
        }

    }

    #[test]
    fn invokes_workbook_host_properties_through_call_by_name() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Option Explicit
Sub Main()
    Dim target As Range
    Set target = CallByName(ActiveSheet, "Range", vbGet, "C3")
    CallByName target, "Value2", vbLet, 18
    Debug.Print CallByName(target, "Value2", vbGet)
    Debug.Print CallByName(target, "Address", vbGet, False, False)
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["18", "C3"]);
        assert_eq!(document.undo_len(), 1);
    }

    #[test]
    fn vba_workbook_saved_controls_dirty_state_in_statement_order() {
        let mut workbook = Document::new(ibis_formats::blank(Kind::Workbook));
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub MarkSaved()
    Debug.Print ThisWorkbook.Saved
    Range("A1").Value2 = 11
    Debug.Print ThisWorkbook.Saved
    ThisWorkbook.Saved = True
    Debug.Print ThisWorkbook.Saved
    Range("B1").Value2 = 22
    Debug.Print ThisWorkbook.Saved
    ThisWorkbook.Saved = True
End Sub

Sub MarkDirty()
    Debug.Print ThisWorkbook.Saved
    ThisWorkbook.Saved = False
    Debug.Print ThisWorkbook.Saved
End Sub

Sub AbortBeforeCommit()
    ThisWorkbook.Saved = True
    Err.Raise 5
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, source, "MarkSaved", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True", "False", "True", "False"]);
        assert!(!workbook.is_dirty());
        let saved = sheet_of_slide(&workbook.presentation().slides[0]).unwrap();
        assert_eq!(saved.cell(0, 1).unwrap().value, CellValue::Number(22.));
        let result = run_workbook_macro(&mut workbook, sheet, source, "MarkDirty", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True", "False"]);
        assert!(workbook.is_dirty());
        assert!(run_workbook_macro(&mut workbook, sheet, source, "AbortBeforeCommit", &[]).is_err());
        assert!(workbook.is_dirty());
        assert!(workbook.undo());
    }

    #[test]
    fn reads_saved_and_unsaved_workbook_paths_in_vba() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let mut runner = WorkbookMacro::load(
            r#"
Sub Main()
    Debug.Print ThisWorkbook.Name
    Debug.Print ActiveWorkbook.FullName
    Debug.Print Application.ActiveWorkbook.Path
End Sub
"#,
        )
        .unwrap();
        assert_eq!(
            runner
                .invoke(&mut document, worksheet, "Main", &[])
                .unwrap()
                .immediate_output,
            ["Book1", "Book1", ""]
        );

        let parent = std::env::temp_dir();
        let path = parent.join("売上.xlsm");
        document.set_file(Some(path.to_str().unwrap().into()));
        assert_eq!(
            runner
                .invoke(&mut document, worksheet, "Main", &[])
                .unwrap()
                .immediate_output,
            [
                "売上.xlsm",
                path.to_str().unwrap(),
                parent
                    .to_str()
                    .unwrap()
                    .trim_end_matches(std::path::MAIN_SEPARATOR)
            ]
        );
        assert_eq!(document.undo_len(), 0);
    }

    #[cfg(not(target_family = "wasm"))]
    #[test]
    fn vba_workbook_save_copy_as_preserves_original_and_saves_staged_cells() {
        let directory = tempfile::tempdir().unwrap();
        let original = directory.path().join("Original.xlsx");
        let bytes = ibis_formats::blank_file(Kind::Workbook).unwrap();
        std::fs::write(&original, &bytes).unwrap();
        let workbook = ibis_formats::open(bytes.clone()).unwrap();
        let mut document = Document::new(workbook.presentation);
        document.set_file(Some(original.to_str().unwrap().to_owned()));
        let worksheet = document.presentation().slides[0].id;
        let mut runner = WorkbookMacro::load(r#"
Sub Main()
    Range("A1").Value2 = 42
    ThisWorkbook.SaveCopyAs FileName:="Copy.xlsx"
    Range("A1").Value2 = 17
    On Error Resume Next
    ThisWorkbook.SaveCopyAs "Copy.xlsx"
    Debug.Print Err.Number
    ThisWorkbook.SaveCopyAs "Original.xlsx"
    Debug.Print Err.Number
    ThisWorkbook.SaveCopyAs "../outside.xlsx"
    Debug.Print Err.Number
    ThisWorkbook.SaveCopyAs "Wrong.xlsm"
    Debug.Print Err.Number
    Debug.Print ThisWorkbook.Name, Range("A1").Value2
End Sub
"#).unwrap();
        runner.set_workbook_source(Some(workbook.source.into()));
        let result = runner.invoke(&mut document, worksheet, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["58", "70", "70", "1004", "Original.xlsx\t17"]);
        let output = std::fs::read(directory.path().join("Copy.xlsx")).unwrap();
        let copied = ibis_formats::open(output).unwrap();
        let mut copy = Document::new(copied.presentation);
        let copy_sheet = copy.presentation().slides[0].id;
        let readback = WorkbookMacro::load("Sub Main()\n Debug.Print Range(\"A1\").Value2\nEnd Sub")
            .unwrap().invoke(&mut copy, copy_sheet, "Main", &[]).unwrap();
        assert_eq!(readback.immediate_output, ["42"]);
        assert_eq!(std::fs::read(original).unwrap(), bytes);
        assert_eq!(document.undo_len(), 1);
    }

    #[cfg(not(target_family = "wasm"))]
    #[test]
    fn vba_save_copy_honors_the_manual_calculate_before_save_setting() {
        use ibis_doc_model::sheet::CellValue;

        let directory = tempfile::tempdir().unwrap();
        let original = directory.path().join("Original.xlsx");
        let bytes = ibis_formats::blank_file(Kind::Workbook).unwrap();
        std::fs::write(&original, &bytes).unwrap();
        let opened = ibis_formats::open(bytes.clone()).unwrap();
        let mut document = Document::new(opened.presentation);
        document.set_file(Some(original.to_str().unwrap().to_owned()));
        let worksheet = document.presentation().slides[0].id;
        let mut runner = WorkbookMacro::load(r#"
Sub Main()
    Range("A1").Value2 = 1
    Range("B1").Formula = "=A1*2"
    Application.Calculation = xlCalculationManual
    Range("A1").Value2 = 3
    Application.CalculateBeforeSave = False
    ThisWorkbook.SaveCopyAs "Stale.xlsx"
    Application.CalculateBeforeSave = True
    ThisWorkbook.SaveCopyAs "Calculated.xlsx"
    Debug.Print Application.CalculateBeforeSave, Range("B1").Value2
End Sub
"#).unwrap();
        runner.set_workbook_source(Some(opened.source.into()));
        let result = runner.invoke(&mut document, worksheet, "Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True\t2"]);
        for (file, expected, calculate) in [
            ("Stale.xlsx", 2., false),
            ("Calculated.xlsx", 6., true),
        ] {
            let output = std::fs::read(directory.path().join(file)).unwrap();
            let copy = ibis_formats::read(&output).unwrap();
            assert_eq!(copy.workbook.as_deref().unwrap().calc_on_save, calculate);
            let sheet = sheet_of_slide(&copy.slides[0]).unwrap();
            assert_eq!(sheet.cell(0, 1).unwrap().value, CellValue::Number(expected));
        }
        assert_eq!(std::fs::read(original).unwrap(), bytes);
    }

    #[test]
    fn independent_vba_enumerates_worksheets_in_workbook_order_until_exit_for() {
        let mut presentation = blank(Kind::Workbook);
        let sheet = presentation.slides[0].id;
        for (suffix, name) in [(1, "Second"), (2, "Third")] {
            let mut other = presentation.slides[0].clone();
            other.id = ibis_doc_model::SlideId(sheet.0 + suffix);
            other.name = Some(name.into());
            presentation.slides.push(other);
        }
        let mut document = Document::new(presentation);
        let result = run_workbook_macro(
            &mut document,
            sheet,
            r#"
Option Explicit
Sub Probe()
    Dim ws As Excel.Worksheet
    Dim n As Long
    Dim cell As Excel.Range
    For Each ws In ThisWorkbook.Worksheets
        n = n + 1
        If n = 2 Then
            Debug.Print ws.Name
            Exit For
        End If
    Next ws
    Debug.Print n
    For Each cell In ws.Range("A1:B2")
        Debug.Print cell.Address
    Next
End Sub
"#,
            "Probe",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            ["Second", "2", "$A$1", "$B$1", "$A$2", "$B$2"]
        );
    }

    #[test]
    fn independent_vba_worksheet_retains_state_for_one_loaded_project() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Private total As Long
Sub Main()
    total = total + 1
    Range("A1") = total
    Debug.Print total
End Sub
"#;
        let mut session = WorkbookMacro::load(source).unwrap();
        let mut isolated = WorkbookMacro::load(source).unwrap();
        for expected in ["1", "2"] {
            assert_eq!(
                session
                    .invoke(&mut document, worksheet, "Main", &[])
                    .unwrap()
                    .immediate_output,
                [expected]
            );
        }
        assert_eq!(
            isolated
                .invoke(&mut document, worksheet, "Main", &[])
                .unwrap()
                .immediate_output,
            ["1"]
        );
    }

    #[test]
    fn independent_vba_worksheet_discards_pending_edits_on_error() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let source = "Sub Run()\nRange(\"A1\").Value2 = 7\nRange(\"A2\").Value2 = 1 / 0\nEnd Sub";
        let error = run_workbook_macro(&mut workbook, id, source, "Run", &[]).unwrap_err();
        assert!(matches!(error, WorkbookMacroError::Runtime(error) if error.number == 11));
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        assert!(sheet.cell(0, 0).is_none());
    }

    #[test]
    fn independent_vba_worksheet_commits_successful_edits_after_handled_errors() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let source = r#"
Sub Run()
    On Error Resume Next
    Range("A1").Value2 = 7
    Range("A2").Value2 = 1 / 0
    Range("A3").Value2 = Err.Number
End Sub
"#;
        run_workbook_macro(&mut workbook, id, source, "Run", &[]).unwrap();
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        assert_eq!(sheet.cell(0, 0).unwrap().value, CellValue::Number(7.0));
        assert!(sheet.cell(1, 0).is_none());
        assert_eq!(sheet.cell(2, 0).unwrap().value, CellValue::Number(11.0));
        assert_eq!(workbook.undo_len(), 1);
        assert!(workbook.undo());
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        assert!(sheet.cell(0, 0).is_none());
        assert!(sheet.cell(2, 0).is_none());
    }

    #[test]
    fn independent_vba_worksheet_offsets_and_resizes_ranges_with_omitted_arguments() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let source = r#"
Sub Run()
    Dim region As Range
    Set region = Range("B2:C3")
    Debug.Print region.Offset(-1, -1).Address
    Debug.Print region.Offset(, 2).Address
    Debug.Print region.Resize(3).Address
    Debug.Print region.Resize(, 1).Address
    Debug.Print region.Offset(ColumnOffset:=2, RowOffset:=-1).Address
    region.Offset(ColumnOffset:=2).Resize(ColumnSize:=1).Value2 = 17
End Sub
Sub Outside()
    Range("A1").Offset(-1).Value2 = 8
End Sub
Sub ZeroSize()
    Range("A1").Resize(0).Value2 = 8
End Sub
Sub UnknownName()
    Debug.Print Range("A1").Offset(Row:=1).Address
End Sub
Sub DuplicateName()
    Debug.Print Range("A1").Resize(1, RowSize:=2).Address
End Sub
"#;
        let mut session = WorkbookMacro::load(source).unwrap();
        assert_eq!(
            session
                .invoke(&mut workbook, id, "Run", &[])
                .unwrap()
                .immediate_output,
            [
                "$A$1:$B$2",
                "$D$2:$E$3",
                "$B$2:$C$4",
                "$B$2:$B$3",
                "$D$1:$E$2"
            ]
        );
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        assert_eq!(sheet.cell(1, 3).unwrap().value, CellValue::Number(17.0));
        assert_eq!(sheet.cell(2, 3).unwrap().value, CellValue::Number(17.0));
        assert!(sheet.cell(1, 4).is_none());
        for (procedure, number) in [
            ("Outside", 1004),
            ("ZeroSize", 1004),
            ("UnknownName", 448),
            ("DuplicateName", 450),
        ] {
            let error = session
                .invoke(&mut workbook, id, procedure, &[])
                .unwrap_err();
            assert!(matches!(error, WorkbookMacroError::Runtime(err) if err.number == number));
        }
        assert_eq!(workbook.undo_len(), 1);
    }

    #[test]
    fn vba_range_sort_compares_numeric_text_without_retyping_cells() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            include_str!("../../ibis-vba/tests/fixtures/worksheet_range_parity.bas"),
            "WorksheetRangeSortParity",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "three\tten\ttwo\tother",
                "two\tthree\tten\tother",
                "8\t5\t8",
                "1004"
            ]
        );
    }

    #[test]
    fn vba_range_sort_uses_named_keys_and_undoes_the_complete_reordering() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Seed()
    Range("A1:D1").Value2 = Array("Name", "Group", "Qty", "Double Qty")
    Range("A2:C2").Value2 = Array("alpha", "Z", 4)
    Range("A3:C3").Value2 = Array("beta", "A", 1)
    Range("A4:C4").Value2 = Array("gamma", "A", 9)
    Range("A5:C5").Value2 = Array("delta", "A", 9)
    Range("D2:D5").FormulaR1C1 = "=RC[-1]*2"
    Range("E2").Value2 = "outside"
    Names.Add "GroupKey", "=Sheet1!$B$1"
End Sub
Sub SortRows()
    Dim sortOrder As Excel.XlSortOrder
    sortOrder = xlDescending
    Range("A1:D5").Sort Order2:=sortOrder, Key2:=Range("C2"), Key1:="GroupKey", Header:=xlYes
    Debug.Print Range("A1").Value2, Range("A2").Value2, Range("A3").Value2, Range("A4").Value2, Range("A5").Value2
    Debug.Print Range("D2").Formula, Range("D2").Value2, Range("E2").Value2
    On Error Resume Next
    Range("A1:D5").Sort Key1:=Range("E1")
    Debug.Print Err.Number
    Err.Clear
    Range("A1:B3,D3").Sort
    Debug.Print Err.Number
End Sub
Sub ReadBack()
    Debug.Print Range("A2").Value2, Range("D2").Formula, Range("D2").Value2
End Sub
"#;
        run_workbook_macro(&mut document, worksheet, source, "Seed", &[]).unwrap();
        let baseline = document.undo_len();
        let result = run_workbook_macro(&mut document, worksheet, source, "SortRows", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "Name\tgamma\tdelta\tbeta\talpha",
                "=C2*2\t18\toutside",
                "1004",
                "1004"
            ]
        );
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        let result = run_workbook_macro(&mut document, worksheet, source, "ReadBack", &[]).unwrap();
        assert_eq!(result.immediate_output, ["alpha\t=C2*2\t8"]);
    }

    #[test]
    fn vba_range_end_follows_sparse_data_and_reports_one_based_coordinates() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            include_str!("../../ibis-vba/tests/fixtures/worksheet_range_parity.bas"),
            "WorksheetRangeEndParity",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "1000000",
                "$D$4\t$D$6",
                "$D$1000000",
                "4\t4",
                "3\t10",
                "$A$20\t$XFD$20",
                "$D$6",
                "1004",
            ]
        );
        let missing = run_workbook_macro(
            &mut document,
            worksheet,
            "Sub MissingDirection()\nDebug.Print Range(\"A1\").End().Address\nEnd Sub",
            "MissingDirection",
            &[],
        );
        assert!(matches!(missing, Err(WorkbookMacroError::Runtime(error)) if error.number == 449));
    }

    #[test]
    fn vba_current_region_expands_to_blank_borders_and_refuses_protected_sheets() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Sub Main()
    Range("B2:D4").Value2 = 7
    Range("B5").Formula = "="""""
    Range("B6").NumberFormat = "0.00"
    Range("B7").Value2 = 12
    Range("F3").Value2 = 3
    Range("XFD1048576").Value2 = 9
    Rows(3).Hidden = True
    Dim region As Range
    Set region = Range("C3").CurrentRegion
    Debug.Print region.Address, region.Rows.Count, region.Columns.Count
    Debug.Print Range("B7").CurrentRegion.Address, Range("F3").CurrentRegion.Address
    Debug.Print Range("XFD1048576").CurrentRegion.Address
    ActiveSheet.Protect
    On Error Resume Next
    Set region = Range("B2").CurrentRegion
    Debug.Print Err.Number, region.Address
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "$B$2:$D$5\t4\t3",
                "$B$7\t$F$3",
                "$XFD$1048576",
                "1004\t$B$2:$D$5",
            ]
        );
        assert_eq!(document.undo_len(), 1);
    }

    #[test]
    fn vba_range_accepts_whole_row_and_column_addresses() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let mut session = WorkbookMacro::load(
            r#"
Sub Run()
    Debug.Print Range("$D:$B").Address, Range("2:$3").Address
    Debug.Print Range("A:C").Rows(1048576).Address
    Debug.Print Range("1:3").Columns(16384).Address
    Debug.Print Range("$XFD:$XFD").CountLarge, Range("1048576:1048576").Count
    Debug.Print Intersect(Range("B:D"), Range("2:3")).Address
    Debug.Print Range("A:A,3:3").Areas.Count
    Debug.Print Range("B:D 2:3").Address
    Debug.Print Range("A3").Range("$1:$2").Address, Range("C1").Range("$A:$B").Address
    Debug.Print Range("C3").Range("A:B 2:3").Address
    Range("B:C").Cells(2, 1).Value2 = 42
    On Error Resume Next
    Debug.Print Range("XFE:XFE").Address
    Debug.Print Err.Number
    Err.Clear
    Debug.Print Range("1048577:1048577").Address
    Debug.Print Err.Number
    Err.Clear
    Debug.Print Range("A1 B1").Address
    Debug.Print Err.Number
End Sub
"#,
        )
        .unwrap();
        assert_eq!(
            session
                .invoke(&mut workbook, id, "Run", &[])
                .unwrap()
                .immediate_output,
            [
                "$B:$D\t$2:$3",
                "$A$1048576:$C$1048576",
                "$XFD$1:$XFD$3",
                "1048576\t16384",
                "$B$2:$D$3",
                "2",
                "$B$2:$D$3",
                "$3:$4\t$C:$D",
                "$C$4:$D$5",
                "1004",
                "1004",
                "1004",
            ]
        );
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        assert_eq!(sheet.cell(1, 1).unwrap().value, CellValue::Number(42.0));
    }

    #[test]
    fn matches_excel_relative_ranges_and_their_worksheet() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let mut session = WorkbookMacro::load(include_str!(
            "../../ibis-vba/tests/fixtures/worksheet_relative_range_parity.bas"
        ))
        .unwrap();
        session
            .invoke(&mut workbook, id, "ProbeRelativeRange", &[])
            .unwrap();
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        for (row, expected) in [
            "$C$3",
            "$E$5,$G$7",
            "$C$3:$D$4",
            "$D$4:$E$5",
            "$C$3:$G$7",
            "$D$4:$E$5",
            "$D$4",
            "Sheet1",
            "Sheet1",
        ]
        .into_iter()
        .enumerate()
        {
            assert_eq!(
                sheet.cell(row as u32, 0).unwrap().value,
                CellValue::Text(expected.into())
            );
        }
        for row in [9, 10] {
            assert!(sheet.cell(row, 0).is_none());
            assert_eq!(sheet.cell(row, 1).unwrap().value, CellValue::Number(1004.0));
        }
    }

    #[test]
    fn independent_vba_resolves_named_range_endpoints_and_range_item() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let mut session = WorkbookMacro::load(
            r#"
Sub Run()
    Dim region As Range
    Set region = ActiveSheet.Range(Cell2:="C3", Cell1:=ActiveSheet.Cells(2, 2))
    Debug.Print ActiveSheet.Range(Cell1:="D4").Address
    Debug.Print region.Item(RowIndex:=3).Address
    Debug.Print region.Item(ColumnIndex:="C", RowIndex:=2).Address
    Debug.Print region(4).Address
    Debug.Print ActiveSheet.Range("B2:C3,K9").Item(5).Address
    Debug.Print region.Rows.Item(RowIndex:=3).Address
    Debug.Print region.Columns.Item(RowIndex:="B").Address
    Debug.Print Cells(ColumnIndex:="D", RowIndex:=2).Address, ActiveSheet.Cells(RowIndex:=2).Address
    Debug.Print region.Cells(RowIndex:=2, ColumnIndex:=1).Address, Application.Cells(2, "C").Address
    Debug.Print Application.Range(Cell1:="F6").Address, Application.Rows(3).Row, Application.Columns("D").Column
    Debug.Print ThisWorkbook.Worksheets(Index:=1).Name, Application.Worksheets(Index:=1).Name
    Debug.Print Range("A1,C3").Areas.Item(Index:=2).Address
    Debug.Print region.Range(Cell2:="B2", Cell1:="A1").Address
    Debug.Print region.Worksheet.Range("A1").Address, region.Application.ActiveSheet.Name
    region.Item(RowIndex:=2, ColumnIndex:=1).Value2 = 17
    region.Range(Cell1:="C3") = 23
End Sub
Sub MissingEndpoint()
    Debug.Print ActiveSheet.Range(Cell2:="B2").Address
End Sub
Sub MissingIndex()
    Debug.Print Range("A1").Item(ColumnIndex:=1).Address
End Sub
Sub UnknownIndex()
    Debug.Print Range("A1").Item(Index:=1).Address
End Sub
Sub InvalidAxis()
    Debug.Print Range("A1").Rows.Item(1, 1).Address
End Sub
Sub OutsideSheet()
    Debug.Print Range("XFD1048576").Item(2).Address
End Sub
Sub MissingIntersectionArgument()
    Debug.Print Intersect(Arg2:=Range("A1")).Address
End Sub
Sub DuplicateGlobalArgument()
    Debug.Print Range("A1", Cell1:="A2").Address
End Sub
Sub MissingCellIndex()
    Debug.Print Application.Cells(ColumnIndex:=2).Address
End Sub
"#,
        )
        .unwrap();
        assert_eq!(
            session
                .invoke(&mut workbook, id, "Run", &[])
                .unwrap()
                .immediate_output,
            [
                "$D$4",
                "$B$3",
                "$D$3",
                "$C$3",
                "$B$4",
                "$B$4:$C$4",
                "$C$2:$C$3",
                "$D$2\t$B$1",
                "$B$3\t$C$2",
                "$F$6\t3\t4",
                "Sheet1\tSheet1",
                "$C$3",
                "$B$2:$C$3",
                "$A$1\tSheet1",
            ]
        );
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        assert_eq!(sheet.cell(2, 1).unwrap().value, CellValue::Number(17.0));
        assert_eq!(sheet.cell(3, 3).unwrap().value, CellValue::Number(23.0));
        for (procedure, expected) in [
            ("MissingEndpoint", 449),
            ("MissingIndex", 449),
            ("UnknownIndex", 448),
            ("InvalidAxis", 1004),
            ("OutsideSheet", 1004),
            ("MissingIntersectionArgument", 449),
            ("DuplicateGlobalArgument", 450),
            ("MissingCellIndex", 449),
        ] {
            let result = session.invoke(&mut workbook, id, procedure, &[]);
            assert!(
                matches!(&result, Err(WorkbookMacroError::Runtime(err)) if err.number == expected),
                "{procedure}: {result:?}"
            );
        }
        assert_eq!(workbook.undo_len(), 1);
    }

    #[test]
    fn reads_workbook_and_sheet_defined_names_without_losing_object_identity() {
        use ibis_doc_model::{Command, SheetCommand};
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let define = |name: &str, sheet, formula: Option<&str>| {
            Command::Sheet(SheetCommand::SetName {
                name: name.into(),
                sheet,
                formula: formula.map(str::to_owned),
            })
        };
        workbook
            .execute(vec![
                define("TaxRate", None, Some("0.125")),
                define("TaxRate", Some(0), Some("0.25")),
                define("AreasProbe", None, Some("Sheet1!$A$1,Sheet1!$C$3")),
            ])
            .unwrap();
        let mut macro_session = WorkbookMacro::load(
            r#"
Option Explicit
Private retained As Excel.Name
Sub Run()
    Dim localName As Excel.Name, entry As Excel.Name
    Set retained = ThisWorkbook.Names.Item(Index:="TaxRate")
    Set localName = ActiveSheet.Names("TaxRate")
    Debug.Print ThisWorkbook.Names.Count, ActiveSheet.Names.Count
    Debug.Print retained.RefersTo, localName.Name, localName.Value
    Debug.Print Application.Names("AreasProbe").RefersToRange.Address
    Debug.Print Application.Names("AreasProbe").RefersToR1C1
    Debug.Print ActiveSheet.Range("D4, AreasProbe, F6").Address
    For Each entry In Names
        Debug.Print entry.Name, entry.Visible
    Next
    On Error Resume Next
    Debug.Print retained.RefersToRange.Address
    Debug.Print Err.Number
End Sub
Sub CheckRetained()
    Debug.Print retained.RefersTo
End Sub
"#,
        )
        .unwrap();
        let result = macro_session.invoke(&mut workbook, id, "Run", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "3\t1",
                "=0.125\tSheet1!TaxRate\t=0.25",
                "$A$1,$C$3",
                "=Sheet1!R1C1,Sheet1!R3C3",
                "$D$4,$A$1,$C$3,$F$6",
                "AreasProbe\tTrue",
                "Sheet1!TaxRate\tTrue",
                "TaxRate\tTrue",
                "1004",
            ]
        );
        workbook
            .execute(vec![define("AreasProbe", None, None)])
            .unwrap();
        let result = macro_session
            .invoke(&mut workbook, id, "CheckRetained", &[])
            .unwrap();
        assert_eq!(result.immediate_output, ["=0.125"]);
    }

    #[test]
    fn writes_defined_names_and_resolves_worksheet_scope_in_range() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let output = run_workbook_macro(
            &mut workbook,
            id,
            r#"
Sub Run()
    Dim globalName As Excel.Name, localName As Excel.Name
    Set globalName = ThisWorkbook.Names.Add(RefersTo:="=Sheet1!$A$1", Name:="RateBand")
    Set localName = ActiveSheet.Names.Add(Name:="RateBand", RefersTo:="=Sheet1!$C$3")
    Debug.Print Range("rateband").Address, localName.Parent.Name
    Debug.Print Range("D4, RATEBAND").Address
    globalName.RefersTo = "=Sheet1!$B$2"
    localName.Delete
    Debug.Print Range("RateBand").Address
    globalName.RefersToR1C1 = "=Sheet1!R4C2"
    Debug.Print Range("RateBand").Address, globalName.RefersToR1C1
    On Error Resume Next
    globalName.RefersTo = "=SUM("
    Debug.Print Err.Number, globalName.RefersTo
    Err.Clear
    Names.Add "A1", "=1"
    Debug.Print Err.Number, Names.Count
End Sub
"#,
            "Run",
            &[],
        )
        .unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "$C$3\tSheet1",
                "$D$4,$C$3",
                "$B$2",
                "$B$4\t=Sheet1!R4C2",
                "1004\t=Sheet1!$B$4",
                "1004\t1"
            ]
        );
        assert_eq!(
            workbook.presentation().workbook.as_ref().unwrap().names[0].formula,
            "Sheet1!$B$4"
        );
        assert_eq!(workbook.undo_len(), 1);
        assert!(workbook.undo());
        assert!(
            workbook
                .presentation()
                .workbook
                .as_ref()
                .unwrap()
                .names
                .is_empty()
        );
    }

    #[test]
    fn adds_hidden_names_by_absolute_r1c1_and_edits_visibility_in_vba() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut workbook, id, r#"
Sub Run()
    Dim entry As Excel.Name
    Set entry = ActiveSheet.Names.Add(Visible:=False, RefersToR1C1:="=Sheet1!R3C2", NameLocal:="LocalizedName")
    Debug.Print entry.Name, entry.RefersTo, entry.Visible
    entry.Visible = True
    Debug.Print entry.Visible, entry.RefersToRange.Address
    Set entry = ThisWorkbook.Names.Add("HiddenRate", "=0.25", False)
    entry.RefersTo = "=0.5"
    Debug.Print entry.Visible, entry.RefersTo
    On Error Resume Next
    Set entry = ThisWorkbook.Names.Add(Name:="RelativeProbe", RefersToR1C1:="=R[1]C[1]")
    Debug.Print Err.Number, ThisWorkbook.Names.Count
End Sub
"#, "Run", &[],
        ).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "Sheet1!LocalizedName\t=Sheet1!$B$3\tFalse",
                "True\t$B$3",
                "False\t=0.5",
                "1004\t2"
            ]
        );
        let names = &workbook.presentation().workbook.as_ref().unwrap().names;
        assert!(!names[0].hidden);
        assert!(names[1].hidden);
        assert_eq!(workbook.undo_len(), 1);
        assert!(workbook.undo());
        assert!(
            workbook
                .presentation()
                .workbook
                .as_ref()
                .unwrap()
                .names
                .is_empty()
        );
    }

    #[test]
    fn formats_cells_through_vba_font_and_interior_objects() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let result = run_workbook_macro(&mut workbook, id, r#"
Option Explicit
Sub Run()
    Dim appearance As Excel.Font
    Range("A1") = 6
    Range("B1").Formula = "=A1*2"
    Set appearance = Range("A1:B1").Font
    appearance.Bold = True
    appearance.Italic = True
    appearance.Strikethrough = True
    appearance.Size = 14.25
    appearance.Name = "Calibri"
    appearance.Color = RGB(1, 2, 3)
    appearance.Underline = xlUnderlineStyleDouble
    Debug.Print appearance.Name, appearance.Size, appearance.Bold, appearance.Italic, appearance.Strikethrough
    Debug.Print appearance.Color, appearance.Underline, appearance.Parent.Address
    Range("A1").Interior.Color = vbRed
    Debug.Print Range("A1").Interior.Color = vbRed, IsNull(Range("A1:B1").Interior.Color)
    Range("B1").ClearFormats
    Debug.Print IsNull(appearance.Bold), Range("B1").Value2, Range("B1").Formula
    Range("A1").Interior.ColorIndex = xlColorIndexNone
    Debug.Print Range("A1").Interior.Color = vbWhite, IsNull(appearance.Color)
End Sub
"#, "Run", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "Calibri\t14.25\tTrue\tTrue\tTrue",
                "197121\t-4119\t$A$1:$B$1",
                "True\tTrue",
                "True\t12\t=A1*2",
                "True\tTrue",
            ]
        );
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        let a1 = &sheet.styles[sheet.cell(0, 0).unwrap().style as usize];
        assert!(a1.bold);
        assert_eq!(a1.fill, None);
        assert_eq!(a1.color.0, 0x010203);
        assert_eq!(workbook.undo_len(), 1);
        assert!(workbook.undo());
        assert!(
            sheet_of_slide(workbook.presentation().slide(id).unwrap())
                .unwrap()
                .cell(0, 0)
                .is_none()
        );
    }

    #[test]
    fn active_cell_and_selection_follow_the_workbook_context() {
        use super::{WorkbookEventRuntime, WorkbookSelection, corners};
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let mut runner = WorkbookMacro::load(
            r#"
Option Explicit
Sub ReadSelection()
    Dim selected As Excel.Range
    Set selected = Application.Selection
    Debug.Print selected.Address, selected.Areas.Count, Application.ActiveCell.Address
    ActiveCell.Value2 = "active"
    Debug.Print Selection.Areas(1).Cells(2, 2).Value2
End Sub
Sub MissingSelection()
    On Error Resume Next
    Debug.Print ActiveCell.Address
    Debug.Print Err.Number
End Sub
"#,
        )
        .unwrap();
        let runtime = WorkbookEventRuntime::default();
        runtime.set_selection(Some(WorkbookSelection {
            goto_scroll: None,
            worksheet: id,
            row: 2,
            column: 2,
            areas: vec![corners(1, 1, 2, 2), corners(4, 4, 4, 4)],
        }));
        runtime.bind(&mut runner);
        let result = runner
            .invoke(&mut workbook, id, "ReadSelection", &[])
            .unwrap();
        assert_eq!(
            result.immediate_output,
            ["$B$2:$C$3,$E$5\t2\t$C$3", "active"]
        );
        runtime.set_selection(None);
        let result = runner
            .invoke(&mut workbook, id, "MissingSelection", &[])
            .unwrap();
        assert_eq!(result.immediate_output, ["1004"]);
    }

    #[test]
    fn range_select_routes_events_and_commits_selection_transactionally() {
        use super::{WorkbookEventRuntime, WorkbookExecution, WorkbookSelection, corners};
        use std::collections::BTreeMap;

        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let mut runtime = WorkbookEventRuntime::default();
        runtime.set_selection(Some(WorkbookSelection {
            goto_scroll: None,
            worksheet: sheet,
            row: 0,
            column: 0,
            areas: vec![corners(0, 0, 0, 0)],
        }));
        let mut runner = WorkbookMacro::load(
            r#"
Sub Run()
    Range("B2:D3").Select
    Debug.Print Range("A1").Value2, ActiveCell.Address
    Range("C3").Activate
    Debug.Print ActiveCell.Address, Selection.Address, Range("A2").Value2
    Range("B2:D3").Select
    Debug.Print ActiveCell.Address, Range("A2").Value2
    Range("F23:G24").Activate
    Debug.Print ActiveCell.Address, Selection.Address, Range("A2").Value2
    Application.EnableEvents = False
    Intersect(Range("A1:G5"), Range("F1,G3")).Select
    Debug.Print Range("A1").Value2, Selection.Address, Range("A2").Value2
    Application.EnableEvents = True
End Sub
Sub Fail()
    Range("C1").Select
    Err.Raise 5
End Sub
"#,
        )
        .unwrap();
        let mut sheets = BTreeMap::from([(
            sheet,
            WorkbookMacro::load(
                r#"
Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    Range("A1").Value2 = Target.Address & ":" & ActiveCell.Address
    Range("A2").Value2 = Range("A2").Value2 + 1
End Sub
"#,
            )
            .unwrap(),
        )]);
        let mut workbook = WorkbookMacro::load(
            r#"
Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    Sh.Range("A1").Value2 = Sh.Range("A1").Value2 & ":" & Target.Areas.Count
End Sub
"#,
        )
        .unwrap();
        let mut enabled = true;
        let mut execute = |procedure| {
            runtime.dispatch(
                &mut document,
                sheet,
                WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure,
                    form: None,
                    arguments: &mut [],
                },
                &mut sheets,
                Some(&mut workbook),
                &mut enabled,
            )
        };
        let result = execute("Run").unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "$B$2:$D$3:$B$2:1\t$B$2",
                "$C$3\t$B$2:$D$3\t1",
                "$B$2\t1",
                "$F$23\t$F$23:$G$24\t2",
                "$F$23:$G$24:$F$23:1\t$F$1,$G$3\t2",
            ]
        );
        assert!(execute("Fail").is_err());
        let selection = runtime.selection().unwrap();
        assert_eq!(selection.areas, [corners(0, 5, 0, 5), corners(2, 6, 2, 6)]);
        assert_eq!(document.undo_len(), 1);
        assert!(enabled);
    }

    #[test]
    fn application_goto_switches_sheets_selects_ranges_and_reports_callback_errors() {
        use super::{WorkbookEventRuntime, WorkbookExecution, WorkbookSelection, corners};
        use ibis_doc_model::{Command, SheetCommand};
        use std::collections::BTreeMap;

        let mut document = Document::new(blank(Kind::Workbook));
        let first = document.presentation().slides[0].id;
        let second = document.ids().new_slide_id();
        let shape = document.ids().new_shape_id();
        document
            .execute(vec![Command::Sheet(SheetCommand::AddSheet {
                index: 1,
                name: "Other Sheet".into(),
                sheet: second,
                shape,
            })])
            .unwrap();
        let mut runtime = WorkbookEventRuntime::default();
        runtime.set_selection(Some(WorkbookSelection {
            worksheet: first,
            row: 0,
            column: 0,
            areas: vec![corners(0, 0, 0, 0)],
            goto_scroll: None,
        }));
        let mut runner = WorkbookMacro::load(
            r#"
Sub Main()
    On Error Resume Next
    Application.Goto
    Debug.Print Err.Number
    On Error GoTo 0
    Application.Goto Scroll:=True, Reference:=Worksheets("Other Sheet").Range("C3:D4")
    Debug.Print ActiveSheet.Name, ActiveCell.Address
    Application.Goto "'Other Sheet'!R[1]C[1]"
    Debug.Print Selection.Address
    Names.Add "Destination", "=Sheet1!$C$6"
    Application.Goto "Destination"
    Debug.Print ActiveSheet.Name, ActiveCell.Address
    Range("A1").Select
    Application.Goto , True
    Debug.Print Selection.Address
End Sub
Sub Blocked()
    ActiveSheet.Range("A1").Locked = False
    ActiveSheet.Protect
    ActiveSheet.EnableSelection = xlUnlockedCells
    On Error Resume Next
    Application.Goto "R7C2"
    Debug.Print Err.Number, ActiveCell.Address
End Sub
"#,
        )
        .unwrap();
        let mut sheets = BTreeMap::from([(
            second,
            WorkbookMacro::load(
                r#"
Private Sub Worksheet_Activate()
    Debug.Print "activate", Me Is ActiveSheet
End Sub
Private Sub Worksheet_SelectionChange(ByVal Target As Range)
    Debug.Print "selection", Target.Address
End Sub
"#,
            )
            .unwrap(),
        )]);
        let mut enabled = true;
        let mut run = |runtime: &mut WorkbookEventRuntime, document: &mut Document, procedure| {
            runtime.dispatch(
                document,
                first,
                WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure,
                    form: None,
                    arguments: &mut [],
                },
                &mut sheets,
                None,
                &mut enabled,
            )
        };
        let result = run(&mut runtime, &mut document, "Main").unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "1004",
                "activate\tTrue",
                "selection\t$C$3:$D$4",
                "Other Sheet\t$C$3",
                "selection\t$D$4",
                "$D$4",
                "Sheet1\t$C$6",
                "$C$6",
            ]
        );
        let selection = runtime.selection().unwrap();
        assert_eq!(
            (
                selection.worksheet,
                selection.row,
                selection.column,
                selection.goto_scroll
            ),
            (first, 5, 2, Some(true))
        );
        let result = run(&mut runtime, &mut document, "Blocked").unwrap();
        assert_eq!(result.immediate_output, ["1004\t$C$6"]);
    }

    #[test]
    fn vba_goto_accepts_a_workbook_qualified_r1c1_address_for_the_open_book() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        document.set_file(Some("D:\\Parities\\Sales' Review.xlsm".into()));
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Sub Main()
    Worksheets.Add After:=ActiveSheet
    ActiveSheet.Name = "Site's data, 2026"
    Dim target As Range
    Set target = ActiveSheet.Range("B3:D5")
    Worksheets(1).Activate
    Application.Goto target.Address(ReferenceStyle:=xlR1C1, External:=True)
    Debug.Print ActiveSheet.Name, Selection.Address
    On Error Resume Next
    Application.Goto "[Different.xlsm]Sheet1!R1C1"
    Debug.Print Err.Number, ActiveSheet.Name, Selection.Address
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "Site's data, 2026\t$B$3:$D$5",
                "1004\tSite's data, 2026\t$B$3:$D$5",
            ]
        );
    }

    #[test]
    fn vba_find_and_replace_share_dialog_matching_and_traversal_options() {
        let mut doc = Document::new(blank(Kind::Workbook));
        let sheet = doc.presentation().slides[0].id;
        let shared = crate::find::SharedSearchOptions::default();
        shared.set(crate::find::RangeSearchOptions { whole: true, by_columns: true, ..Default::default() });
        let mut runner = super::WorkbookMacro::load(r#"Sub Run()
    Range("A2") = "prefix"
    Range("B1") = "pre"
    Range("D1") = "Ａ"
    Debug.Print Range("A1:B2").Find("pre").Address
    Range("A1:B2").Replace What:="pre", Replacement:="PRE", LookAt:=xlPart, SearchOrder:=xlByRows, MatchByte:=True
End Sub
Sub FindAgain()
    Debug.Print Range("A1:B2").Find("PRE").Address
End Sub
Sub FindWidth()
    Debug.Print Range("D1").Find("A") Is Nothing
End Sub"#).unwrap();
        runner.share_search_options(shared.clone());
        assert_eq!(runner.invoke(&mut doc, sheet, "Run", &[]).unwrap().immediate_output, ["$B$1"]);
        let after_macro = shared.get();
        assert!(!after_macro.whole && !after_macro.by_columns);
        assert!(after_macro.match_byte);
        assert_eq!(runner.invoke(&mut doc, sheet, "FindWidth", &[]).unwrap().immediate_output, ["True"]);
        shared.set(crate::find::RangeSearchOptions { by_columns: true, match_byte: false, ..after_macro });
        assert_eq!(runner.invoke(&mut doc, sheet, "FindWidth", &[]).unwrap().immediate_output, ["False"]);
        assert_eq!(runner.invoke(&mut doc, sheet, "FindAgain", &[]).unwrap().immediate_output, ["$A$2"]);
    }

    #[test]
    fn vba_find_scope_survives_runner_changes_and_replace() {
        use crate::find::{FindLookIn, SharedSearchOptions};
        let mut doc = Document::new(blank(Kind::Workbook));
        let sheet = doc.presentation().slides[0].id;
        let shared = SharedSearchOptions::default();
        let mut first = WorkbookMacro::load(r#"Sub Run()
    Range("A1").Formula = "=2+3"
    Debug.Print Range("A1").Find("2+3", LookIn:=xlValues) Is Nothing
End Sub
Sub ReplaceMissing()
    Range("B1").Replace What:="absent", Replacement:="text"
End Sub"#).unwrap();
        first.share_search_options(shared.clone());
        assert_eq!(first.invoke(&mut doc, sheet, "Run", &[]).unwrap().immediate_output, ["True"]);
        assert_eq!(shared.get().look_in, Some(FindLookIn::Values));
        let mut second = WorkbookMacro::load(r#"Sub Run()
    Debug.Print Range("A1").Find("2+3") Is Nothing
End Sub"#).unwrap();
        second.share_search_options(shared.clone());
        assert_eq!(second.invoke(&mut doc, sheet, "Run", &[]).unwrap().immediate_output, ["True"]);
        first.invoke(&mut doc, sheet, "ReplaceMissing", &[]).unwrap();
        assert_eq!(shared.get().look_in, Some(FindLookIn::Formulas));
        assert_eq!(second.invoke(&mut doc, sheet, "Run", &[]).unwrap().immediate_output, ["False"]);
    }

    #[test]
    fn vba_previous_selections_tracks_four_successful_jumps_in_the_workbook() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let runtime = super::WorkbookEventRuntime::default();
        let history = std::rc::Rc::new(std::cell::RefCell::new(super::SelectionHistory::default()));
        runtime.share_selection_history(history.clone());
        let mut runner = WorkbookMacro::load(
            r#"
Sub Main()
    Dim origin As Range
    Dim selected As Variant
    Set origin = Application.PreviousSelections(Index:=1)
    Debug.Print origin.Address, origin.Worksheet.Name
    Range("C3,D4").Select
    Application.Goto Range("D6")
    Debug.Print Application.PreviousSelections(1).Address
    Application.Goto Range("E7")
    Application.Goto Range("F8")
    Application.Goto Range("G9")
    Application.EnableEvents = False
    Application.Goto Range("H10")
    On Error Resume Next
    Application.Goto "[Different.xlsm]Sheet1!R1C1"
    Debug.Print Err.Number
    Err.Clear
    Set origin = Application.PreviousSelections(5)
    Debug.Print Err.Number
    On Error GoTo 0
    selected = Application.PreviousSelections
    Debug.Print LBound(selected), UBound(selected)
    Debug.Print selected(1).Address, selected(2).Address, selected(3).Address, selected(4).Address
End Sub
Sub ReadBack()
    Debug.Print Application.PreviousSelections(1).Address
End Sub
Sub AbortJump()
    Application.Goto Range("I11")
    Err.Raise 5
End Sub
"#,
        )
        .unwrap();
        runtime.bind(&mut runner);
        assert!(
            runner
                .invoke(&mut document, worksheet, "ReadBack", &[])
                .is_err()
        );
        history.borrow_mut().remember(super::WorkbookSelection {
            worksheet,
            row: 1,
            column: 1,
            areas: vec![super::corners(1, 1, 2, 2)],
            goto_scroll: None,
        });
        let result = runner
            .invoke(&mut document, worksheet, "Main", &[])
            .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "$B$2:$C$3\tSheet1",
                "$C$3,$D$4",
                "1004",
                "9",
                "1\t4",
                "$G$9\t$F$8\t$E$7\t$D$6",
            ]
        );
        assert!(
            runner
                .invoke(&mut document, worksheet, "AbortJump", &[])
                .is_err()
        );
        let result = runner
            .invoke(&mut document, worksheet, "ReadBack", &[])
            .unwrap();
        assert_eq!(result.immediate_output, ["$G$9"]);
        assert_eq!(document.undo_len(), 0);
    }

    #[test]
    fn activates_worksheets_with_routed_events_and_restores_last_selection() {
        use super::{WorkbookEventRuntime, WorkbookExecution, WorkbookSelection, corners};
        use ibis_doc_model::{Command, SheetCommand};
        use std::collections::BTreeMap;

        let mut document = Document::new(blank(Kind::Workbook));
        let first = document.presentation().slides[0].id;
        let second = document.ids().new_slide_id();
        let shape = document.ids().new_shape_id();
        document
            .execute(vec![Command::Sheet(SheetCommand::AddSheet {
                index: 1,
                name: "Other".into(),
                sheet: second,
                shape,
            })])
            .unwrap();
        let baseline = document.undo_len();
        let mut runtime = WorkbookEventRuntime::default();
        let original = WorkbookSelection {
            goto_scroll: None,
            worksheet: first,
            row: 2,
            column: 3,
            areas: vec![corners(2, 3, 2, 3)],
        };
        runtime.set_selection(Some(original));
        let mut runner = WorkbookMacro::load(
            r#"
Sub Run()
    Worksheets("Other").Activate
    Worksheets("Other").Activate
    Debug.Print ActiveSheet.Name, ActiveCell.Address
    Range("C6").Select
    Worksheets(1).Activate
    Debug.Print ActiveSheet.Name, ActiveCell.Address
    Worksheets("Other").Activate
    Debug.Print ActiveSheet.Name, ActiveCell.Address
End Sub
Sub Fail()
    Worksheets(1).Activate
    Range("D5") = 9
    Err.Raise 5
End Sub
"#,
        )
        .unwrap();
        let mut sheets = BTreeMap::from([
            (
                first,
                WorkbookMacro::load(
                    r#"
Private Sub Worksheet_Deactivate()
    Debug.Print "leave", Me Is ActiveSheet
End Sub
"#,
                )
                .unwrap(),
            ),
            (
                second,
                WorkbookMacro::load(
                    r#"
Private Sub Worksheet_Activate()
    Debug.Print "arrive", Me Is ActiveSheet
    Range("A1") = Range("A1").Value2 + 1
End Sub
Private Sub Worksheet_Deactivate()
    Application.EnableEvents = False
End Sub
"#,
                )
                .unwrap(),
            ),
        ]);
        let mut workbook = WorkbookMacro::load(
            r#"
Private Sub Workbook_SheetActivate(ByVal Sh As Worksheet)
    Debug.Print "book", Sh Is ActiveSheet
End Sub
"#,
        )
        .unwrap();
        let mut enabled = true;
        let mut run =
            |runtime: &mut WorkbookEventRuntime, document: &mut Document, sheet, procedure| {
                runtime.dispatch(
                    document,
                    sheet,
                    WorkbookExecution::Procedure {
                        runner: &mut runner,
                        procedure,
                        form: None,
                        arguments: &mut [],
                    },
                    &mut sheets,
                    Some(&mut workbook),
                    &mut enabled,
                )
            };
        assert_eq!(
            run(&mut runtime, &mut document, first, "Run")
                .unwrap()
                .immediate_output,
            [
                "leave\tFalse",
                "arrive\tTrue",
                "book\tTrue",
                "Other\t$A$1",
                "Sheet1\t$D$3",
                "Other\t$C$6"
            ]
        );
        let selection = runtime.selection().unwrap();
        assert_eq!(
            (selection.worksheet, selection.row, selection.column),
            (second, 5, 2)
        );
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(run(&mut runtime, &mut document, second, "Fail").is_err());
        assert_eq!(runtime.selection().unwrap().worksheet, second);
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(!enabled);
        let other = sheet_of_slide(document.presentation().slide(second).unwrap()).unwrap();
        assert_eq!(other.cell(0, 0).unwrap().value, CellValue::Number(1.));
    }

    #[test]
    fn vba_range_next_and_previous_navigate_the_sheet_without_selecting() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Verify()
    Range("B2").Select
    Debug.Print Range("B2").Previous.Address, Range("B2").Next.Address
    Debug.Print Range("B2:D3,F1").Next.Address, ActiveCell.Address
    Range("D2,A3,G4").Locked = False
    ActiveSheet.Protect
    Debug.Print Range("B2").Next.Address, Range("A3").Previous.Address
    Debug.Print Range("D2").Next.Address, Range("G4").Next.Address
    Debug.Print Range("D2").Previous.Address, ActiveCell.Address
    ActiveSheet.Unprotect
    On Error Resume Next
    Debug.Print Range("XFD3").Next.Address
    Debug.Print Err.Number, ActiveCell.Address
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "Verify", &[]).unwrap();
        assert_eq!(result.immediate_output, [
            "$A$2\t$C$2", "$C$2\t$B$2", "$D$2\t$D$2", "$A$3\t$D$2", "$G$4\t$B$2", "1004\t$B$2",
        ]);
    }

    #[test]
    fn enables_selection_for_only_unlocked_cells_across_macro_calls() {
        use super::{WorkbookSelection, corners};
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let mut runner = WorkbookMacro::load(
            r#"
Option Explicit
Sub Configure()
    Dim mode As Excel.XlEnableSelection
    mode = xlUnlockedCells
    ActiveSheet.EnableSelection = mode
    Range("B1").Locked = False
    Range("C1").Select
    Debug.Print ActiveSheet.EnableSelection, ActiveCell.Address
End Sub
Sub Apply()
    ActiveSheet.Protect
    Range("B1").Select
    On Error Resume Next
    Range("A1:B1").Select
    Debug.Print Err.Number, ActiveSheet.EnableSelection, Selection.Address
    ActiveSheet.EnableSelection = xlNoSelection
    Err.Clear
    Range("B1").Select
    Debug.Print Err.Number, ActiveSheet.EnableSelection
    ActiveSheet.Unprotect
    ActiveSheet.Protect
    Debug.Print ActiveSheet.EnableSelection
    ActiveSheet.EnableSelection = xlNoRestrictions
    Range("A1").Select
    Debug.Print Selection.Address
End Sub
"#,
        )
        .unwrap();
        runner.set_selection(Some(WorkbookSelection {
            goto_scroll: None,
            worksheet: sheet,
            row: 0,
            column: 0,
            areas: vec![corners(0, 0, 0, 0)],
        }));
        assert_eq!(
            runner
                .invoke(&mut document, sheet, "Configure", &[])
                .unwrap()
                .immediate_output,
            ["1\t$C$1"]
        );
        assert_eq!(
            runner
                .invoke(&mut document, sheet, "Apply", &[])
                .unwrap()
                .immediate_output,
            ["1004\t1\t$B$1", "1004\t-4142", "-4142", "$A$1"]
        );
        assert_eq!(document.undo_len(), 2);
    }

    #[test]
    fn range_protection_properties_are_tri_state_and_enforce_sheet_protection() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            sheet,
            r#"
Option Explicit
Sub Main()
    Debug.Print Range("A1:B1").Locked, Range("A1:B1").FormulaHidden
    Range("A1").Locked = False
    Range("B1").FormulaHidden = True
    Debug.Print Range("A1").Locked, Range("B1").FormulaHidden
    Debug.Print IsNull(Range("A1:B1").Locked), IsNull(Range("A1:B1").FormulaHidden)
    ActiveSheet.Protect AllowFormattingCells:=True
    Range("A1").Value2 = 42
    On Error Resume Next
    Range("B1").Value2 = 21
    Debug.Print Err.Number, Range("A1").Value2
    Err.Clear
    Range("B1").Locked = False
    Debug.Print Err.Number, Range("B1").Locked
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "True\tFalse",
                "False\tTrue",
                "True\tTrue",
                "1004\t42",
                "1004\tTrue"
            ]
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        let reverted = sheet_of_slide(document.presentation().slide(sheet).unwrap()).unwrap();
        assert!(reverted.protection.is_none());
        assert!(reverted.cell(0, 0).is_none());
    }

    #[test]
    fn workbook_and_worksheet_protection_enforce_passwords_and_locked_cells() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub ProtectProbe()
    ThisWorkbook.Protect Structure:=True, Password:="Book-Pass"
    ActiveSheet.Protect AllowFormattingCells:=True, DrawingObjects:=False, Password:="Sheet-Pass"
    Debug.Print ThisWorkbook.ProtectStructure, ThisWorkbook.ProtectWindows
    Debug.Print ActiveSheet.ProtectContents, ActiveSheet.ProtectDrawingObjects, ActiveSheet.ProtectScenarios
    On Error Resume Next
    Range("A1") = "locked"
    Debug.Print Err.Number
    Err.Clear
    ActiveSheet.Unprotect Password:="sheet-pass"
    Debug.Print Err.Number, ActiveSheet.ProtectContents
    Err.Clear
    ThisWorkbook.Unprotect
    Debug.Print Err.Number, ThisWorkbook.ProtectStructure
    Range("A1").Font.Bold = True
End Sub
Sub UnprotectProbe()
    ThisWorkbook.Unprotect Password:="Book-Pass"
    ActiveSheet.Unprotect "Sheet-Pass"
    Range("A1") = "updated"
    Debug.Print ActiveSheet.ProtectContents, ThisWorkbook.ProtectStructure, Range("A1").Value2
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, id, source, "ProtectProbe", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "True\tFalse",
                "True\tFalse\tTrue",
                "1004",
                "1004\tTrue",
                "1004\tTrue"
            ]
        );
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        let cell = sheet.cell(0, 0).unwrap();
        assert_eq!(cell.value, CellValue::Empty);
        assert!(sheet.styles[cell.style as usize].bold);
        assert_eq!(workbook.undo_len(), 1);
        let result = run_workbook_macro(&mut workbook, id, source, "UnprotectProbe", &[]).unwrap();
        assert_eq!(result.immediate_output, ["False\tFalse\tupdated"]);
        assert!(workbook.undo());
        assert!(
            sheet_of_slide(workbook.presentation().slide(id).unwrap())
                .unwrap()
                .protection
                .is_some()
        );
        assert!(
            workbook
                .presentation()
                .workbook
                .as_ref()
                .unwrap()
                .protection
                .is_some()
        );
    }

    #[test]
    fn validation_alerts_survive_hiding_and_xlsx_roundtrip() {
        let source_bytes = include_bytes!("fixtures/row-fit-shared-border.xlsx").as_slice();
        let opened = ibis_formats::open(source_bytes).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let id = workbook.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub SetMessages()
    With Range("U1").Validation
        .Add Type:=xlValidateWholeNumber, AlertStyle:=xlValidAlertWarning, Operator:=xlGreaterEqual, Formula1:=5
        .InputTitle = "Quantity"
        .InputMessage = "Use five or more"
        .ErrorTitle = "Invalid quantity"
        .ErrorMessage = "Check the quantity"
        .ShowInput = False
        .ShowError = False
        .Modify Formula1:=6
        Debug.Print .ShowInput, .ShowError, .InputTitle, .ErrorTitle
        On Error Resume Next
        .InputTitle = String(33, "x")
        Debug.Print Err.Number, .InputTitle
    End With
End Sub
Sub ReadMessages()
    With Range("U1").Validation
        Debug.Print .ShowInput, .ShowError, .InputMessage, .ErrorMessage, .AlertStyle, .Formula1
        .ShowInput = True
        .ShowError = True
        Debug.Print .ShowInput, .ShowError, .InputTitle, .ErrorTitle
    End With
End Sub
"#;
        let written = run_workbook_macro(&mut workbook, id, source, "SetMessages", &[]).unwrap();
        assert_eq!(
            written.immediate_output,
            ["False\tFalse\tQuantity\tInvalid quantity", "1004\tQuantity"]
        );
        let saved = opened
            .source
            .save(
                workbook.presentation(),
                ibis_formats::SaveOptions::default(),
            )
            .unwrap();
        let reopened = ibis_formats::open(saved).unwrap();
        let mut workbook = Document::new(reopened.presentation);
        let id = workbook.presentation().slides[0].id;
        let read = run_workbook_macro(&mut workbook, id, source, "ReadMessages", &[]).unwrap();
        assert_eq!(
            read.immediate_output,
            [
                "False\tFalse\tUse five or more\tCheck the quantity\t2\t6",
                "True\tTrue\tQuantity\tInvalid quantity",
            ]
        );
    }

    #[test]
    fn adds_and_checks_excel_validation_rules_from_vba() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let source = include_str!("../../ibis-vba/tests/fixtures/worksheet_validation_parity.bas");
        let result =
            run_workbook_macro(&mut workbook, id, source, "WorksheetValidationParity", &[])
                .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "1\t2\t1\t5\t10",
                "True\tFalse\tTrue",
                "False",
                "True\tTrue",
                "Blue,Red\tTrue\tFalse",
                "True\tFalse",
                "=C2>D2\tTrue\tFalse",
                "True\tTrue\tFalse",
                "False\t2\t5",
                "1004",
                "1004",
                "1004",
                "255",
            ]
        );
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        assert_eq!(sheet.validations.len(), 7);
        assert_eq!(workbook.undo_len(), 1);
        assert!(workbook.undo());
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        assert!(sheet.validations.is_empty());
    }

    #[test]
    fn edits_outer_inside_and_diagonal_borders_through_indexed_objects() {
        use ibis_doc_model::BorderLine;
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let source = include_str!("../../ibis-vba/tests/fixtures/worksheet_borders_parity.bas");
        let result =
            run_workbook_macro(&mut workbook, id, source, "WorksheetBordersParity", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "-4115\t-4138\t197121\t$B$2:$D$4",
                "True\t0\t4",
                "-4142\t-4118",
                "-4118",
                "-4142",
                "1004",
                "0\t4\t4"
            ]
        );
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        let style = |row, col| &sheet.styles[sheet.cell(row, col).unwrap().style as usize];
        assert!(style(1, 1).top.is_none());
        assert_eq!(style(1, 2).top.unwrap().line, BorderLine::MediumDashed);
        assert_eq!(style(1, 2).top.unwrap().color.0, 0x010203);
        assert_eq!(style(2, 2).bottom.unwrap().line, BorderLine::DashDot);
        assert_eq!(style(2, 2).right.unwrap().line, BorderLine::Dotted);
        assert!(style(2, 1).right.is_none());
        assert_eq!(style(2, 2).diagonal_up.unwrap().line, BorderLine::Double);
        assert!(style(1, 3).right.is_none());
        assert!(style(3, 2).bottom.is_none());
        assert_eq!(workbook.undo_len(), 1);
        assert!(workbook.undo());
    }

    #[test]
    fn keeps_workbook_theme_indices_and_per_cell_tints_in_vba() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut workbook,
            id,
            r#"
Option Explicit
Sub Run()
    Range("A1").Font.ThemeColor = xlThemeColorAccent2
    Range("B1").Font.ThemeColor = xlThemeColorAccent5
    Debug.Print IsNull(Range("A1:B1").Font.ThemeColor)
    Range("A1:B1").Font.TintAndShade = 0.25
    Range("B1").Font.TintAndShade = -0.5
    Range("A1:B1").Font.ThemeColor = xlThemeColorAccent3
    Debug.Print Range("A1:B1").Font.ThemeColor, IsNull(Range("A1:B1").Font.TintAndShade)
    Range("A1").Interior.ThemeColor = xlThemeColorDark1
    On Error Resume Next
    Range("A1:B1").Interior.TintAndShade = 0.5
    Debug.Print Err.Number, Range("A1").Interior.ThemeColor, Range("A1").Interior.TintAndShade
End Sub
"#,
            "Run",
            &[],
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["True", "7\tTrue", "1004\t1\t0"]);
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        let a1 = &sheet.styles[sheet.cell(0, 0).unwrap().style as usize];
        let b1 = &sheet.styles[sheet.cell(0, 1).unwrap().style as usize];
        assert_eq!(
            a1.color_theme.map(|theme| (theme.index, theme.tint)),
            Some((6, 250_000))
        );
        assert_eq!(
            b1.color_theme.map(|theme| (theme.index, theme.tint)),
            Some((6, -500_000))
        );
        assert_eq!(workbook.undo_len(), 1);
    }

    #[test]
    fn vba_changes_calculation_mode_and_recalculates_on_demand() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let output = run_workbook_macro(
            &mut workbook,
            id,
            r#"
Sub Run()
    Debug.Print Application.Calculation = xlCalculationAutomatic
    Range("A1") = 2
    Range("B1").Formula = "=A1*3"
    Application.Calculation = xlCalculationManual
    Range("A1") = 5
    Debug.Print Range("B1").Value2
    Calculate
    Debug.Print Range("B1").Value2
    Range("A1") = 7
    Application.Calculation = xlCalculationSemiautomatic
    Debug.Print Application.Calculation, Range("B1").Value2
End Sub
"#,
            "Run",
            &[],
        )
        .unwrap();
        assert_eq!(output.immediate_output, ["True", "6", "15", "2\t21"]);
        assert_eq!(
            workbook.presentation().workbook.as_ref().unwrap().calc_mode,
            CalcMode::AutoNoTable
        );
        assert_eq!(workbook.undo_len(), 1);
        assert!(workbook.undo());
        assert_eq!(
            workbook.presentation().workbook.as_ref().unwrap().calc_mode,
            CalcMode::Auto
        );
    }

    #[test]
    fn independent_vba_runs_the_worksheet_range_parity_probe() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let source = include_str!("../../ibis-vba/tests/fixtures/worksheet_range_parity.bas");
        let result =
            run_workbook_macro(&mut workbook, id, source, "WorksheetRangeParity", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "endpoints\t$B$2:$C$3\t$D$4",
                "item\t$B$3\t$D$3",
                "default\t$C$3",
                "first-area\t$B$4",
                "axis\t$B$4:$C$4\t$C$2:$C$3",
                "r1c1\tR2C2:R3C3",
                "external\t[Book1]Sheet1!$B$2:$C$3",
                "global-range\t$A$1",
                "intersect\t$C$3",
                "axis-error\t1004",
                "boundary-error\t1004",
            ],
        );
        assert_eq!(workbook.undo_len(), 0);
    }

    #[test]
    fn independent_vba_promotes_variant_members_of_chained_host_expressions() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let entry = r#"
Sub Run()
    Range("A1").Formula = "=1+1"
    Debug.Print VarType(32767 - Range("A1").HasFormula)
    Debug.Print VarType(32767 - ThisWorkbook.Worksheets(1).Range("A1,C1").Areas.Item(1).HasFormula)
    Dim bookSheets As Worksheets
    Set bookSheets = ThisWorkbook.Worksheets
    Debug.Print VarType(32767 - bookSheets(1).Range("A1").HasFormula)
    Debug.Print VarType(32767 - Helpers.FirstCell().HasFormula)
    Debug.Print VarType(32767 - FirstCell().HasFormula)
    Dim target As Range, textValue As Variant
    Set target = Range("B1")
    target.Value2 = True
    Debug.Print VarType(32767 - target), VarType(32767 - Range("B1"))
    target.Value2 = 7
    textValue = "2"
    With ThisWorkbook.Worksheets(1)
        Debug.Print .Range("B1") > textValue, target.Value2 > textValue
    End With
    On Error Resume Next
    Debug.Print 32767 - Helpers.FixedValue()
    Debug.Print Err.Number
End Sub
"#;
        let helpers = ibis_vba::parse_module(
            r#"
Public Function FirstCell() As Range
    Set FirstCell = ActiveSheet.Range("A1")
End Function
Public Function FixedValue() As Integer
    FixedValue = -1
End Function
"#,
        )
        .unwrap();
        let mut session = WorkbookMacro::load(entry).unwrap();
        session
            .attach_standard_modules("Entry", entry, vec![("Helpers", helpers)], &[], &[])
            .unwrap();
        assert_eq!(
            session
                .invoke(&mut workbook, id, "Run", &[])
                .unwrap()
                .immediate_output,
            ["3", "3", "3", "3", "3", "3\t3", "False\tFalse", "6"]
        );
    }

    #[test]
    fn vba_promotes_boolean_variants_from_range_format_properties() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub Run()
    Dim wrapped As Range, merged As Range
    Set wrapped = Range("A1")
    Set merged = Range("C1:D1")
    wrapped.WrapText = True
    merged.Merge

    Debug.Print VarType(32767 - wrapped.WrapText), 32767 - wrapped.WrapText
    Debug.Print VarType(32767 - Range("C1").MergeArea.MergeCells), 32767 - merged.MergeCells
    Debug.Print IsNull(32767 - Range("A1:B1").WrapText)
    Debug.Print VarType(32767 - Range("A2").WrapText)
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, source, "Run", &[]).unwrap();
        assert_eq!(result.immediate_output, ["3\t32768", "3\t32768", "True", "2"]);
    }

    #[test]
    fn independent_vba_inspects_object_types_without_reading_the_default_member() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let mut session = WorkbookMacro::load(
            r#"
Sub Run()
    Debug.Print TypeName(Range("A1")), VBA.IsObject(Range("A1")), IsObject(Nothing), IsObject(Empty)
    Debug.Print TypeName(Nothing), TypeName(Null), TypeName(CLng(1))
End Sub
"#,
        )
        .unwrap();
        assert_eq!(
            session
                .invoke(&mut workbook, id, "Run", &[])
                .unwrap()
                .immediate_output,
            ["Range\tTrue\tTrue\tFalse", "Nothing\tNull\tLong"]
        );
    }

    #[test]
    fn independent_vba_formats_local_a1_and_r1c1_addresses() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let source = r#"
Sub Run()
    Debug.Print Range("B2:C4").Address(RowAbsolute:=False)
    Debug.Print Range("B2:C4").Address(ColumnAbsolute:=False)
    Debug.Print Range("B2:C4").Address(ReferenceStyle:=xlR1C1)
    Debug.Print Range("B2:C4").Address(False, False, xlR1C1, , Range("C3"))
    Debug.Print Range("A1").Address(False, False, xlR1C1)
    Debug.Print Columns(3).Address(ColumnAbsolute:=False)
End Sub
Sub InvalidStyle()
    Debug.Print Range("A1").Address(ReferenceStyle:=42)
End Sub
"#;
        let mut session = WorkbookMacro::load(source).unwrap();
        assert_eq!(
            session
                .invoke(&mut workbook, id, "Run", &[])
                .unwrap()
                .immediate_output,
            [
                "$B2:$C4",
                "B$2:C$4",
                "R2C2:R4C3",
                "R[-1]C[-1]:R[1]C",
                "RC",
                "C:C"
            ]
        );
        let error = session
            .invoke(&mut workbook, id, "InvalidStyle", &[])
            .unwrap_err();
        assert!(matches!(error, WorkbookMacroError::Runtime(err) if err.number == 1004));
        assert_eq!(workbook.undo_len(), 0);
    }

    #[test]
    fn vba_areas_preserves_parent_identity_and_exposes_collection_properties() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub Verify()
    Dim areas As Excel.Areas
    Dim member As Excel.Range
    Dim parent As Excel.Range
    Dim rowsOnly As Excel.Range
    Set parent = Range("C3,A1:B2")
    Set areas = parent.Areas
    Set member = areas.Item(Index:=2)
    Debug.Print areas.Count, member.AddressLocal
    Debug.Print areas.Application Is Application
    Debug.Print areas.Creator = xlCreatorCode, VarType(areas.Creator), Hex(areas.Creator)
    Debug.Print areas(1).Address
    Debug.Print member.AddressLocal(False, False, xlR1C1, , Range("B2"))
    Debug.Print TypeName(areas.Parent), areas.Parent Is parent, areas.Parent.Address
    Set rowsOnly = member.Rows
    Debug.Print member.Areas.Parent.Count, rowsOnly.Areas.Parent.Count
    On Error Resume Next
    Set member = areas.Item
    Debug.Print Err.Number
    Err.Clear
    Set member = areas.Item(1, 2)
    Debug.Print Err.Number
    Err.Clear
    Set member = areas.Item(0)
    Debug.Print Err.Number
    Err.Clear
    Set member = areas.Item(3)
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, sheet, source, "Verify", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "2\t$A$1:$B$2",
                "True",
                "True\t3\t5843454C",
                "$C$3",
                "R[-1]C[-1]:RC",
                "Range\tTrue\t$C$3,$A$1:$B$2",
                "4\t2",
                "449",
                "450",
                "1004",
                "1004",
            ]
        );
        assert_eq!(workbook.undo_len(), 0);
    }

    #[test]
    fn independent_vba_qualifies_external_range_addresses_with_the_source_sheet() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let source = r#"
Sub Run()
    Debug.Print ThisWorkbook.Worksheets(1).Range("B2:C3").Address(External:=True)
    Debug.Print Range("A1,C3").Address(External:=True, ReferenceStyle:=xlR1C1)
    Debug.Print Range("C3").Address(External:=False)
End Sub
"#;
        assert_eq!(
            run_workbook_macro(&mut workbook, id, source, "Run", &[])
                .unwrap()
                .immediate_output,
            [
                "[Book1]Sheet1!$B$2:$C$3",
                "[Book1]Sheet1!R1C1,R3C3",
                "$C$3"
            ]
        );
        workbook.set_file(Some("D:\\Parities\\Sales' Review.xlsm".into()));
        workbook.presentation_mut().slides[0].name = Some("Site's data".into());
        assert_eq!(
            run_workbook_macro(&mut workbook, id, source, "Run", &[])
                .unwrap()
                .immediate_output,
            [
                "'[Sales'' Review.xlsm]Site''s data'!$B$2:$C$3",
                "'[Sales'' Review.xlsm]Site''s data'!R1C1,R3C3",
                "$C$3",
            ]
        );
        assert_eq!(workbook.undo_len(), 0);
    }

    #[test]
    fn independent_vba_worksheet_selects_rows_and_columns_relative_to_a_range() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let source = r#"
Sub Run()
    Dim area As Range
    Set area = Range("B2:D5")
    Debug.Print area.Rows.Count, area.Columns.Count
    Debug.Print area.Rows.Item(5).Address
    Debug.Print area.Columns("B").Address
    Debug.Print ActiveSheet.Rows(10).Address
    Debug.Print Columns("D").Address
    area.Columns.Item(2).Value2 = 21
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, id, source, "Run", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["4\t3", "$B$6:$D$6", "$C$2:$C$5", "$10:$10", "$D:$D"]
        );
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        for row in 1..5 {
            assert_eq!(sheet.cell(row, 2).unwrap().value, CellValue::Number(21.0));
            assert!(sheet.cell(row, 1).is_none());
        }
    }

    #[test]
    fn vba_format_search_parity_probe_records_find_and_replace_results() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let sheet = workbook.presentation().slides[0].id;
        run_workbook_macro(
            &mut workbook,
            sheet,
            include_str!("../../ibis-vba/tests/fixtures/worksheet_format_search_parity.bas"),
            "WorksheetFormatSearchParity",
            &[],
        )
        .unwrap();
        let contents = sheet_of_slide(workbook.presentation().slide(sheet).unwrap()).unwrap();
        let expected = [
            CellValue::Text("$A$2".into()),
            CellValue::Text("$A$3".into()),
            CellValue::Text("$A$2".into()),
            CellValue::Text("$A$4".into()),
            CellValue::Bool(true),
            CellValue::Text("True|False|False".into()),
            CellValue::Text("alpha|alpha|".into()),
            CellValue::Text("0.00|0.00".into()),
        ];
        for (row, value) in expected.iter().enumerate() {
            assert_eq!(
                &contents.cell(row as u32, 5).unwrap().value,
                value,
                "F{}",
                row + 1
            );
        }
    }

    #[test]
    fn runs_selected_cases_from_the_integrated_excel_parity_suite() {
        use ibis_vba::Value;

        let source = include_str!("../../ibis-vba/tests/fixtures/windows_excel_parity_suite.bas");
        let mut runner = WorkbookMacro::load(source).unwrap();
        macro_rules! fixture {
            ($module:literal, $file:literal) => {
                (
                    $module,
                    ibis_vba::parse_module(include_str!(concat!(
                        "../../ibis-vba/tests/fixtures/",
                        $file
                    )))
                    .unwrap(),
                )
            };
        }
        runner
            .attach_standard_modules(
                "ExcelParitySuite",
                source,
                vec![
                    fixture!("LanguageParityProbe", "language_parity.bas"),
                    fixture!("ErrorLineProbe", "error_line_parity.bas"),
                    fixture!("ByRefArrayElementProbe", "byref_array_element.bas"),
                    fixture!("WorksheetArrayParityProbe", "worksheet_array_parity.bas"),
                    fixture!("FormulaArrayParityProbe", "worksheet_formula_array_parity.bas"),
                    fixture!("FormatPictureParityProbe", "format_picture_parity.bas"),
                    fixture!("WorksheetDatesParityProbe", "worksheet_dates_parity.bas"),
                    fixture!("FixedPointProbe", "fixed_point_parity.bas"),
                    fixture!("HijriParityProbe", "hijri_parity.bas"),
                    fixture!("WorksheetRangeParityProbe", "worksheet_range_parity.bas"),
                    fixture!("WorksheetUnionParityProbe", "worksheet_union_parity.bas"),
                    fixture!("WorksheetFindParityProbe", "worksheet_find_parity.bas"),
                    fixture!("WorksheetEventsParityProbe", "worksheet_events_parity.bas"),
                ],
                &[],
                &[],
            )
            .unwrap();
        for (case, output) in [
            ("legacy-array-formulas", "Partial clear error\t1004"),
            ("format-pictures", "Rounded-to-zero negative section\t[zero]"),
        ] {
            let mut workbook = Document::new(blank(Kind::Workbook));
            let id = workbook.presentation().slides[0].id;
            let result = runner.invoke(&mut workbook, id, "RunExcelParity", &[Value::Text(case.into())]).unwrap();
            assert_eq!(result.immediate_output.len(), 9);
            assert!(result.immediate_output.iter().any(|line| line == output));
            assert_eq!(result.immediate_output.last().unwrap(), &format!("end\t{case}"));
        }
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let result = runner
            .invoke(
                &mut workbook,
                id,
                "RunExcelParity",
                &[Value::Text("union".into())],
            )
            .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "begin\tunion",
                "$A$8:$B$9,$B$9:$C$10\t1\t$A$8:$A$9\t$8:$8",
                "end\tunion"
            ]
        );
        let result = runner
            .invoke(
                &mut workbook,
                id,
                "RunExcelParity",
                &[Value::Text("byref".into())],
            )
            .unwrap();
        assert_eq!(
            result.immediate_output.first().map(String::as_str),
            Some("begin\tbyref")
        );
        assert_eq!(
            result.immediate_output.last().map(String::as_str),
            Some("end\tbyref")
        );
        let result = runner
            .invoke(
                &mut workbook,
                id,
                "RunExcelParity",
                &[Value::Text("factory-indexing".into())],
            )
            .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "begin\tfactory-indexing",
                "57\tAI\t3",
                "32768\t3",
                "9",
                "end\tfactory-indexing",
            ]
        );
        let result = runner
            .invoke(
                &mut workbook,
                id,
                "RunExcelParity",
                &[Value::Text("error-line".into())],
            )
            .unwrap();
        assert_eq!(result.immediate_output[0], "begin\terror-line");
        assert!(result.immediate_output.contains(&"clear\t10".into()));
        assert!(result.immediate_output.contains(&"callee\t20\t13".into()));
        assert_eq!(result.immediate_output.last().unwrap(), "end\terror-line");
        let result = runner
            .invoke(
                &mut workbook,
                id,
                "RunExcelParity",
                &[Value::Text("loop-precision".into())],
            )
            .unwrap();
        assert_eq!(
            result.immediate_output.first().unwrap(),
            "begin\tloop-precision"
        );
        assert!(
            result
                .immediate_output
                .contains(&"currency\t2\tTrue".into())
        );
        assert_eq!(
            result.immediate_output.last().unwrap(),
            "end\tloop-precision"
        );
        let result = runner
            .invoke(
                &mut workbook,
                id,
                "RunExcelParity",
                &[Value::Text("scalar-byval-and-week".into())],
            )
            .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "begin\tscalar-byval-and-week",
                "42\t99\t42",
                "42\t99\t42",
                "42\t99\t42",
                "42\t99\t42",
                "43",
                "52\t52",
                "53\t53",
                "1\t1",
                "1\t1",
                "1\t1",
                "53\t1",
                "end\tscalar-byval-and-week",
            ]
        );
        let result = runner.invoke(
            &mut workbook,
            id,
            "RunExcelParity",
            &[Value::Text("unknown".into())],
        );
        assert!(matches!(result, Err(WorkbookMacroError::Runtime(error)) if error.number == 5));

        let mut runtime = super::WorkbookEventRuntime::default();
        runtime.set_selection(Some(super::WorkbookSelection {
            goto_scroll: None,
            worksheet: id,
            row: 0,
            column: 0,
            areas: vec![super::corners(0, 0, 0, 0)],
        }));
        let mut sheets = std::collections::BTreeMap::from([(
            id,
            WorkbookMacro::load(include_str!(
                "../../ibis-vba/tests/fixtures/worksheet_selection_parity.txt"
            ))
            .unwrap(),
        )]);
        let mut events = WorkbookMacro::load(include_str!(
            "../../ibis-vba/tests/fixtures/workbook_selection_parity.txt"
        ))
        .unwrap();
        let mut enabled = true;
        let result = runtime
            .dispatch(
                &mut workbook,
                id,
                super::WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure: "RunExcelParity",
                    form: None,
                    arguments: &mut [Value::Text("selection".into())],
                },
                &mut sheets,
                Some(&mut events),
                &mut enabled,
            )
            .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "begin\tselection",
                "selection\t$B$3,$D$5\t$B$3,$D$5\t$B$3,$D$5:2",
                "selection-single\t$F$8\tFalse",
                "selection-suppressed\t$F$8",
                "end\tselection",
            ]
        );
        assert!(enabled);
    }

    #[test]
    fn independent_vba_runs_the_native_union_comparison() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let source = include_str!("../../ibis-vba/tests/fixtures/worksheet_union_parity.bas");
        run_workbook_macro(&mut workbook, id, source, "WorksheetUnionParity", &[]).unwrap();
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        for (row, expected) in [
            (
                1,
                [
                    CellValue::Text("$A$8:$B$9,$B$9:$C$10".into()),
                    CellValue::Number(1.0),
                    CellValue::Text("$A$8:$A$9".into()),
                    CellValue::Text("$8:$8".into()),
                ],
            ),
            (
                15,
                [
                    CellValue::Number(8.0),
                    CellValue::Text("$A$8:$A$9".into()),
                    CellValue::Text("$D$1,$A$1:$A$2".into()),
                    CellValue::Text("$A$1:$A$3".into()),
                ],
            ),
        ] {
            for (col, value) in expected.into_iter().enumerate() {
                assert_eq!(sheet.cell(row, col as u32).unwrap().value, value);
            }
        }
    }

    #[test]
    fn independent_vba_unions_ranges_with_named_arguments_and_limits() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let source = r#"
Sub Run()
    Dim combined As Range
    Set combined = Application.Union(Arg30:=Range("A2"), Arg2:=Range("D1"), Arg1:=Range("A1"))
    Debug.Print combined.Address, combined.Areas.Count
    Debug.Print Union(Range("A1"), Range("A3"), Range("A2")).Address
    On Error Resume Next
    Set combined = Union(Arg2:=Range("A1"), Arg3:=Range("A3"))
    Debug.Print Err.Number
    Err.Clear
    Set combined = Union(Range("A1"), 5)
    Debug.Print Err.Number
End Sub
"#;
        assert_eq!(
            run_workbook_macro(&mut workbook, id, source, "Run", &[])
                .unwrap()
                .immediate_output,
            ["$D$1,$A$1:$A$2\t2", "$A$1:$A$3", "449", "13"]
        );
        assert_eq!(workbook.undo_len(), 0);
    }

    #[test]
    fn independent_vba_sets_row_heights_for_disjoint_and_virtual_rows() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let original_rows = sheet_of_slide(workbook.presentation().slide(id).unwrap())
            .unwrap()
            .rows
            .len();
        let source = r#"
Sub Run()
    Range("B1:C2,F2500").RowHeight = 21.5
    Debug.Print Range("A1:A2,A2500").RowHeight, Range("C1:C2").Height
    Range("B2").RowHeight = 0
    Debug.Print Range("A1:A2").RowHeight, Rows(2).Hidden
    MeProtected
    On Error Resume Next
    Range("A1").RowHeight = 410
    Debug.Print Err.Number
    Err.Clear
    Range("A1").RowHeight = Null
    Debug.Print Err.Number
End Sub

Private Sub MeProtected()
    ActiveSheet.Protect
    On Error Resume Next
    Range("A1").RowHeight = 18
    Debug.Print Err.Number, Range("A1").RowHeight
    ActiveSheet.Unprotect
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, id, source, "Run", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["21.5\t43", "Null\tTrue", "1004\t21.5", "1004", "94"]
        );
        assert_eq!(workbook.undo_len(), 1);
        assert!(workbook.undo());
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        assert_eq!(sheet.rows.len(), original_rows);
    }

    #[test]
    fn vba_range_value_text_uses_excel_input_and_respects_the_target_format() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = include_str!("../../ibis-vba/tests/fixtures/worksheet_value_text_parity.bas");
        run_workbook_macro(
            &mut document,
            worksheet,
            source,
            "VerifyVbaValueStrings",
            &[],
        )
        .unwrap();
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        for (row, expected) in [
            (1, "value formula|2|=1+1|5|5|True|General|0"),
            (2, "value2 formula|2|=1+1|5|5|True|General|0"),
            (3, "value invalid|before|before|8|8|False|General|1004"),
            (4, "value2 invalid|before|before|8|8|False|General|1004"),
            (5, "value numeric|123|123|5|5|False|General|0"),
            (6, "value2 numeric|123|123|5|5|False|General|0"),
            (7, "value date|45293|45293|5|7|False|m/d/yy|0"),
            (8, "value2 date|45293|45293|5|7|False|m/d/yy|0"),
            (9, "value2 literalfmt|=1+1|=1+1|8|8|False|@|0"),
            (10, "value2 apostrophe|=1+1|=1+1|8|8|False|General|0"),
            (11, "value2 signed|+1+1|+1+1|8|8|False|General|0"),
            (12, "value2 spaces| =1+1| =1+1|8|8|False|General|0"),
            (15, "value2 equal|=|=|8|8|False|General|0"),
            (16, "value2 empty|||0|0|False|General|0"),
            (17, "value2 numericfmt|00123|00123|8|8|False|@|0"),
        ] {
            let actual = sheet.cell(row - 1, 0).unwrap().value.clone();
            assert_eq!(
                actual,
                CellValue::Text(expected.into()),
                "comparison row A{row}"
            );
        }
        assert_eq!(sheet.cell(12, 11).unwrap().value, CellValue::Bool(true));
        assert_eq!(
            sheet.cell(13, 11).unwrap().value,
            CellValue::Error(super::CellError::NA)
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
    }

    #[test]
    fn vba_range_value_array_uses_excel_input_and_keeps_a_handled_prefix() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let source = include_str!("../../ibis-vba/tests/fixtures/worksheet_value_text_parity.bas");
        run_workbook_macro(
            &mut document,
            worksheet,
            source,
            "VerifyVbaArrayValueStrings",
            &[],
        )
        .unwrap();
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        for (row, expected) in [
            "array 1|2|5|True|General|=1+1|8|False|@",
            "array 2|123|5|False|General|00123|8|False|@",
            "array 3|45293|5|False|m/d/yy|2024-01-02|8|False|@",
            "array 4|=1+1|8|False|General|=1+1|8|False|@",
            "array 5|True|11|False|General|TRUE|8|False|@",
            "array 6||0|False|General||8|False|@",
            "array 7|+1+1|8|False|General|+1+1|8|False|@",
            "onedim|123|5|False|General|2|5|True|General",
            "invalid|7|written|before",
        ]
        .into_iter()
        .enumerate()
        {
            let actual = &sheet.cell(row as u32, 0).unwrap().value;
            assert_eq!(
                actual,
                &CellValue::Text(expected.into()),
                "comparison row A{}",
                row + 1
            );
        }
    }

    #[test]
    fn vba_failed_range_value_array_suppresses_events_and_unhandled_failure_rolls_back() {
        use super::{WorkbookEventRuntime, WorkbookExecution};
        use std::collections::BTreeMap;

        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        run_workbook_macro(
            &mut document,
            worksheet,
            "Sub Setup()\nRange(\"J1:K2\").Value2 = \"before\"\nEnd Sub",
            "Setup",
            &[],
        )
        .unwrap();
        let baseline = document.undo_len();
        let mut runner = WorkbookMacro::load(
            r#"
Sub Handled()
    Dim v(1 To 2, 1 To 2) As Variant
    v(1, 1) = "one"
    v(1, 2) = "two"
    v(2, 1) = "=1+"
    v(2, 2) = "four"
    On Error Resume Next
    Range("J1:K2").Value2 = v
    Debug.Print Err.Number, Range("J1").Value2, Range("K1").Value2, Range("J2").Value2, Range("K2").Value2
    Range("A1").Value2 = 1
End Sub
Sub Unhandled()
    Range("J1:K1").Value2 = Array("not committed", "=1+")
End Sub
"#,
        )
        .unwrap();
        let mut sheets = BTreeMap::from([(
            worksheet,
            WorkbookMacro::load(
                "Private Sub Worksheet_Change(ByVal Target As Range)\nDebug.Print \"changed\", Target.Address\nEnd Sub",
            )
            .unwrap(),
        )]);
        let mut runtime = WorkbookEventRuntime::default();
        let mut execute = |document: &mut Document, procedure| {
            runtime.dispatch(
                document,
                worksheet,
                WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure,
                    form: None,
                    arguments: &mut [],
                },
                &mut sheets,
                None,
                &mut true,
            )
        };
        let output = execute(&mut document, "Handled").unwrap().immediate_output;
        assert_eq!(output, ["7\tone\ttwo\tbefore\tbefore", "changed\t$A$1"]);
        assert_eq!(document.undo_len(), baseline + 1);
        let error = execute(&mut document, "Unhandled").unwrap_err();
        assert!(matches!(error, WorkbookMacroError::Runtime(error) if error.number == 7));
        assert_eq!(document.undo_len(), baseline + 1);
        let read = |document: &Document| {
            sheet_of_slide(document.presentation().slide(worksheet).unwrap())
                .unwrap()
                .cell(0, 9)
                .unwrap()
                .value
                .clone()
        };
        assert_eq!(read(&document), CellValue::Text("one".into()));
        assert!(document.undo());
        assert_eq!(read(&document), CellValue::Text("before".into()));
    }

    #[test]
    fn vba_range_value_text_handles_mixed_formats_and_rejects_invalid_formulas_atomically() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Sub Run()
    Range("A1").NumberFormat = "@"
    Range("A1:A2").Value2 = "=3+4"
    Debug.Print Range("A1").Value2, Range("A2").Value2, Range("A1").HasFormula, Range("A2").HasFormula
    On Error Resume Next
    Range("A1:A2").Value2 = "=1+"
    Debug.Print Err.Number, Range("A1").Value2, Range("A2").Value2
End Sub
"#,
            "Run",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            ["=3+4\t7\tFalse\tTrue", "1004\t=3+4\t7"]
        );
    }

    #[test]
    fn independent_vba_reads_and_writes_r1c1_formulas_at_each_cell() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let source = r#"
Sub Run()
    Range("A2").Value2 = 5
    Range("A3").Value2 = 10
    Range("B2:B3").FormulaR1C1 = "=RC[-1]*2"
    Debug.Print Range("B2").Formula, Range("B3").Formula, Range("B3").Value2
    Dim expressions As Variant
    expressions = Range("B2:B3").FormulaR1C1
    Debug.Print expressions(1, 1), expressions(2, 1), Range("A2").FormulaR1C1
    Range("C2:C3").FormulaR1C1 = expressions
    Debug.Print Range("C2").Formula, Range("C3").Value2, Len(Range("E1").FormulaR1C1)
    Range("A6:B6").FormulaR1C1 = "=RC[-1]"
    Debug.Print Range("A6").FormulaR1C1, IsEmpty(Range("B6").Value2)
    Range("B7").FormulaR1C1 = "=A2"
    Debug.Print Range("B7").Formula, Range("B7").Text
    On Error Resume Next
    Range("A8:B8").FormulaR1C1 = "=R1C16385"
    Debug.Print Err.Number, IsEmpty(Range("B8").Value2)
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, id, source, "Run", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "=A2*2\t=A3*2\t20",
                "=RC[-1]*2\t=RC[-1]*2\t5",
                "=B2*2\t40\t0",
                "=RC[16383]\tFalse",
                "='A2'\t#NAME?",
                "1004\tTrue"
            ]
        );
        assert_eq!(workbook.undo_len(), 1);
        assert!(workbook.undo());
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        assert!(sheet.cell(1, 1).is_none_or(|cell| cell.formula.is_none()));
    }

    #[test]
    fn vba_range_use_standard_dimensions_reset_custom_sizes_and_reopen() {
        let opened = ibis_formats::open(ibis_formats::blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub SetSizes()
    Range("A1").ColumnWidth = 24
    Range("A1").RowHeight = 34
End Sub

Sub ResetSizes()
    Debug.Print Range("A1").UseStandardHeight, Range("A1").UseStandardWidth
    Debug.Print IsNull(Range("A1:B2").UseStandardHeight), IsNull(Range("A1:B2").UseStandardWidth)
    Range("A1").UseStandardWidth = False
    Debug.Print Range("A1").UseStandardWidth
    Range("A1:B2").UseStandardHeight = True
    Range("A1:B2").UseStandardWidth = True
    ReadSizes
    ActiveSheet.Protect
    On Error Resume Next
    Range("A1").UseStandardWidth = True
    Debug.Print Err.Number
    ActiveSheet.Unprotect
End Sub

Sub ReadSizes()
    Debug.Print Range("A1:B2").UseStandardHeight, Range("A1:B2").UseStandardWidth
End Sub
"#;
        run_workbook_macro(&mut workbook, sheet, source, "SetSizes", &[]).unwrap();
        let result = run_workbook_macro(&mut workbook, sheet, source, "ResetSizes", &[]).unwrap();
        assert_eq!(result.immediate_output, ["False\tFalse", "True\tTrue", "False", "True\tTrue", "1004"]);
        let saved = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let mut reopened = Document::new(ibis_formats::open(saved).unwrap().presentation);
        let restored = sheet_of_slide(&reopened.presentation().slides[0]).unwrap();
        assert!(!restored.custom_rows.contains(&0));
        assert!(!restored.custom_columns.contains(&0));
        let sheet2 = reopened.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reopened, sheet2, source, "ReadSizes", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True\tTrue"]);
        assert!(workbook.undo());
        let original = sheet_of_slide(&workbook.presentation().slides[0]).unwrap();
        assert!(original.custom_rows.contains(&0));
        assert!(original.custom_columns.contains(&0));
    }

    #[test]
    fn worksheet_standard_dimensions_keep_custom_columns_through_undo_and_save() {
        let opened = ibis_formats::open(ibis_formats::blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let id = workbook.presentation().slides[0].id;
        let source = r#"
Sub Run()
    Dim original As Double, oldHeight As Double
    original = ActiveSheet.StandardWidth
    oldHeight = ActiveSheet.StandardHeight
    Columns(2).ColumnWidth = 7
    ActiveSheet.StandardWidth = 16
    Debug.Print ActiveSheet.StandardWidth > original, ActiveSheet.StandardHeight = oldHeight
    Debug.Print Columns(1).ColumnWidth = ActiveSheet.StandardWidth, Columns(2).ColumnWidth
    Debug.Print Columns(16384).ColumnWidth = ActiveSheet.StandardWidth
    ActiveSheet.Protect
    On Error Resume Next
    ActiveSheet.StandardWidth = 11
    Debug.Print Err.Number
    ActiveSheet.Unprotect
    Err.Clear
    ActiveSheet.StandardWidth = 256
    Debug.Print Err.Number
End Sub
"#;
        let original = sheet_of_slide(workbook.presentation().slide(id).unwrap())
            .unwrap()
            .default_column;
        let result = run_workbook_macro(&mut workbook, id, source, "Run", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["True\tTrue", "True\t7", "True", "1004", "1004"]
        );
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        let expected = (sheet.default_column, sheet.columns[1]);
        assert_ne!(expected.0, original);
        assert_eq!(workbook.undo_len(), 1);
        assert!(workbook.undo());
        assert_eq!(
            sheet_of_slide(workbook.presentation().slide(id).unwrap())
                .unwrap()
                .default_column,
            original
        );
        assert!(workbook.redo());
        let bytes = opened
            .source
            .save(
                workbook.presentation(),
                ibis_formats::SaveOptions::default(),
            )
            .unwrap();
        let reopened = ibis_formats::read(&bytes).unwrap();
        let sheet = sheet_of_slide(&reopened.slides[0]).unwrap();
        assert_eq!((sheet.default_column, sheet.columns[1]), expected);
        assert_eq!(sheet.columns[0], expected.0);
        assert!(!sheet.custom_columns.contains(&0));
        assert!(sheet.custom_columns.contains(&1));
    }

    #[test]
    fn vba_application_run_resolves_the_current_workbook_and_passes_argument_values() {
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        document.set_file(Some("/tmp/Sale's.xlsm".into()));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Dim x As Long, book As Workbook, collection As Workbooks
    x = 5
    Set collection = Application.Workbooks
    Set book = collection.Item(Index:="sale's.xlsm")
    Debug.Print book Is ThisWorkbook, collection.Count, Workbooks(1) Is book
    Debug.Print Application.Run("'Sale''s.xlsm'!Twice", x, 3), x
    For Each book In Workbooks
        Debug.Print book.Name
    Next
    On Error Resume Next
    Application.Run "'other.xlsm'!Twice", 8
    Debug.Print Err.Number
End Sub
Public Function Twice(ByRef x As Long, Optional multiplier As Long = 2) As Long
    x = x * multiplier
    Twice = x
End Function
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(result.immediate_output, ["True\t1\tTrue", "15\t5", "Sale's.xlsm", "1004"]);
    }

    #[test]
    fn vba_worksheet_consolidation_properties_report_persisted_imported_settings() {
        let opened = ibis_formats::open(ibis_formats::blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let code = r#"
Sub InspectSettings()
    Dim sources As Variant, options As Variant
    sources = Worksheets(1).ConsolidationSources
    options = Worksheets(1).ConsolidationOptions
    Debug.Print IsEmpty(sources), Worksheets(1).ConsolidationFunction, LBound(options), UBound(options)
    Debug.Print options(1), options(2), options(3)
    If Not IsEmpty(sources) Then Debug.Print LBound(sources), UBound(sources), sources(1)
End Sub
"#;
        let original = run_workbook_macro(&mut document, sheet, code, "InspectSettings", &[]).unwrap();
        assert_eq!(original.immediate_output, ["True\t-4157\t1\t3", "False\tFalse\tFalse"]);

        let mut package = ibis_ooxml::Package::open(
            opened.source.save(document.presentation(), Default::default()).unwrap(),
        ).unwrap();
        let part = package.xml_mut("xl/worksheets/sheet1.xml").unwrap();
        let root = part.root_element().unwrap();
        let settings = part.append_element(root, "dataConsolidate");
        part.set_attr(settings, "function", "countNums");
        part.set_attr(settings, "topLabels", "1");
        part.set_attr(settings, "link", "1");
        let references = part.append_element(settings, "dataRefs");
        part.set_attr(references, "count", "1");
        let reference = part.append_element(references, "dataRef");
        part.set_attr(reference, "sheet", "Sheet1");
        part.set_attr(reference, "ref", "A1:A3");
        let imported = ibis_formats::open(package.save(Default::default()).unwrap()).unwrap();
        let mut document = Document::new(imported.presentation);
        let sheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(&mut document, sheet, code, "InspectSettings", &[]).unwrap();
        assert_eq!(result.immediate_output, ["False\t-4113\t1\t3", "True\tFalse\tTrue", "1\t1\tSheet1!R1C1:R3C1"]);
    }

    #[test]
    fn vba_worksheet_copy_supports_named_placement_without_aliasing_cells() {
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Prepare()
    Range("A1").Value2 = 40
    Range("B1").Formula = "=A1+2"
    Worksheets.Add After:=Worksheets(1)
End Sub
Sub CopySheet()
    Worksheets(1).Copy After:=Worksheets(2)
    Debug.Print ActiveSheet.Index, Worksheets.Count, Range("B1").Value2
    Range("A1").Value2 = 100
    Debug.Print Worksheets(1).Range("A1").Value2, Range("B1").Value2
End Sub
"#;
        run_workbook_macro(&mut document, sheet, source, "Prepare", &[]).unwrap();
        let output = run_workbook_macro(&mut document, sheet, source, "CopySheet", &[])
            .unwrap().immediate_output;
        assert_eq!(output, ["3\t3\t42", "40\t102"]);
        assert!(document.undo());
        assert_eq!(document.presentation().slides.len(), 2);
    }

    #[test]
    fn vba_worksheet_copy_keeps_independent_drawings_and_alternative_text() {
        let opened = ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Prepare()
    Dim item As Shape
    Set item = ActiveSheet.Shapes.AddShape(msoShapeRectangle, 10, 20, 30, 40)
    item.Name = "Badge"
    item.AlternativeText = "Original drawing"
    item.Fill.ForeColor.RGB = RGB(10, 23, 123)
End Sub
Sub CopyDrawing()
    Worksheets(1).Copy After:=Worksheets(1)
    Dim original As Shape, duplicate As Shape
    Set original = Worksheets(1).Shapes("Badge")
    Set duplicate = Worksheets(2).Shapes("Badge")
    Debug.Print original Is duplicate, duplicate.AlternativeText
    duplicate.Left = 50
    Debug.Print original.Left, duplicate.Left
End Sub
Sub CheckDrawing()
    Debug.Print Worksheets(1).Shapes("Badge").Left, Worksheets(2).Shapes("Badge").Left
    Debug.Print Worksheets(2).Shapes("Badge").AlternativeText
End Sub
"#;
        run_workbook_macro(&mut document, sheet, source, "Prepare", &[]).unwrap();
        let result = run_workbook_macro(&mut document, sheet, source, "CopyDrawing", &[]).unwrap();
        assert_eq!(result.immediate_output, ["False\tOriginal drawing", "10\t50"]);
        assert!(document.undo());
        assert_eq!(document.presentation().slides.len(), 1);
        assert!(document.redo());
        let bytes = opened.source.save(document.presentation(), Default::default()).unwrap();
        let mut document = Document::new(ibis_formats::open(bytes).unwrap().presentation);
        let sheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(&mut document, sheet, source, "CheckDrawing", &[]).unwrap();
        assert_eq!(result.immediate_output, ["10\t50", "Original drawing"]);
    }

    #[test]
    fn independent_vba_sets_column_widths_for_disjoint_and_virtual_columns() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let original_columns = sheet_of_slide(workbook.presentation().slide(id).unwrap())
            .unwrap()
            .columns
            .len();
        let source = r#"
Sub Run()
    Range("B1:C2,XFD10").ColumnWidth = "12"
    Debug.Print Range("B4,C9,XFD1").ColumnWidth
    Columns(3).ColumnWidth = 0
    Debug.Print Range("B2:C2").ColumnWidth, Columns(3).Hidden, Range("C7").ColumnWidth
    Columns(3).ColumnWidth = 255
    Debug.Print Columns(3).Hidden, Range("C7").ColumnWidth
    ActiveSheet.Protect
    On Error Resume Next
    Range("B1").ColumnWidth = 5
    Debug.Print Err.Number, Range("B1").ColumnWidth
    ActiveSheet.Unprotect
    Err.Clear
    Range("B1").ColumnWidth = 256
    Debug.Print Err.Number
    Err.Clear
    Range("B1").ColumnWidth = "not a width"
    Debug.Print Err.Number
    Err.Clear
    Range("B1").ColumnWidth = Null
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, id, source, "Run", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "12",
                "Null\tTrue\t0",
                "False\t255",
                "1004\t12",
                "1004",
                "13",
                "94"
            ]
        );
        assert_eq!(workbook.undo_len(), 1);
        assert!(workbook.undo());
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        assert_eq!(sheet.columns.len(), original_columns);
        assert!(!sheet.is_col_hidden(2));
    }

    #[test]
    fn independent_vba_measures_range_dimensions_and_offsets_in_points() {
        use ibis_doc_model::{Command, EMU_PER_POINT, SheetCommand, sheet_command::Axis};
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        workbook
            .execute(vec![
                Command::Sheet(SheetCommand::SetSize {
                    sheet: id,
                    axis: Axis::Rows,
                    first: 0,
                    last: 1,
                    size: 20 * EMU_PER_POINT,
                }),
                Command::Sheet(SheetCommand::SetSize {
                    sheet: id,
                    axis: Axis::Columns,
                    first: 0,
                    last: 1,
                    size: 60 * EMU_PER_POINT,
                }),
                Command::Sheet(SheetCommand::SetHidden {
                    sheet: id,
                    axis: Axis::Rows,
                    first: 1,
                    last: 1,
                    hidden: true,
                }),
            ])
            .unwrap();
        let sheet = sheet_of_slide(workbook.presentation().slide(id).unwrap()).unwrap();
        let default_row = sheet.default_row as f64 / EMU_PER_POINT as f64;
        let source = r#"
Sub Run()
    Debug.Print Range("A1:B2").Height, Range("A1:B2").Width
    Debug.Print Range("B2").Top, Range("B2").Left, VarType(Range("B2").Width)
    Debug.Print Range("A1048576").Height, Range("B1,D4").Width
End Sub
"#;
        let evaluation = run_workbook_macro(&mut workbook, id, source, "Run", &[]).unwrap();
        assert_eq!(
            evaluation.immediate_output,
            [
                "20\t120".to_string(),
                "20\t60\t5".to_string(),
                format!("{default_row}\t60")
            ]
        );
        assert_eq!(workbook.undo_len(), 1);
    }

    #[test]
    fn vba_formula2_preserves_array_evaluation_and_rejects_partial_spill_edits() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Option Explicit
Sub Check()
    Range("A1").Formula2 = "=SEQUENCE(2,2)"
    Debug.Print Range("A1").Formula2, Range("A1#").Address, Range("B2").Value2
    Range("D1:E1").Formula2 = Array("=SUM(A1#)", "label")
    Dim formulas As Variant
    formulas = Range("D1:F1").Formula2
    Debug.Print formulas(1, 1), formulas(1, 2), Len(formulas(1, 3)), Range("D1").Value2
    On Error Resume Next
    Range("B2").Formula2 = "=99"
    Debug.Print Err.Number, Range("B2").Value2
    Err.Clear
    Range("F1").Formula2 = "=1+"
    Debug.Print Err.Number, IsEmpty(Range("F1").Value2)
    Err.Clear
    Range("A1").Formula2 = "=1"
    Debug.Print Range("A1").HasSpill, IsEmpty(Range("B2").Value2)
    On Error GoTo 0
    Range("G2").Value2 = 77
    Range("G1").Formula2 = "=SEQUENCE(2)"
    Debug.Print IsError(Range("G1").Value2), Range("G1").HasSpill
    Range("G1").Formula2 = "=10"
    Debug.Print Range("G1").Value2, Range("G2").Value2
End Sub
"#,
            "Check",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "=SEQUENCE(2,2)\t$A$1:$B$2\t4",
                "=SUM(A1#)\tlabel\t0\t10",
                "1004\t4",
                "1004\tTrue",
                "False\tTrue",
                "True\tFalse",
                "10\t77",
            ]
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
    }

    #[test]
    fn vba_formula2_r1c1_evaluates_array_formulas_relative_to_each_target() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Option Explicit
Sub Check()
    Range("A1").Value2 = 2
    Range("B1").Formula2R1C1 = "=SEQUENCE(RC[-1])"
    Debug.Print Range("B1").Formula2, Range("B1").Formula2R1C1, Range("B2").Value2
    Range("D1:E1").Formula2R1C1 = Array("=SUM(RC[-2]#)", "label")
    Debug.Print Range("D1").Formula2, Range("D1").Value2
    Dim formulas As Variant
    formulas = Range("D1:E1").Formula2R1C1
    Debug.Print formulas(1, 1), formulas(1, 2)
    Range("A4:A5").Value2 = 2
    Range("B4:B5").Formula2R1C1 = "=SEQUENCE(1,RC[-1])"
    Debug.Print Range("B4").Formula2, Range("B5").Formula2, Range("C5").Value2
    On Error Resume Next
    Range("D7:E7").Formula2R1C1 = Array("=1", "=R1C16385")
    Debug.Print Err.Number, IsEmpty(Range("D7").Value2)
    Err.Clear
    Range("B2").Formula2R1C1 = "=4"
    Debug.Print Err.Number, Range("B2").Value2
End Sub
"#,
            "Check",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "=SEQUENCE(A1)\t=SEQUENCE(RC[-1])\t2",
                "=SUM(B1#)\t3",
                "=SUM(RC[-2]#)\tlabel",
                "=SEQUENCE(1,A4)\t=SEQUENCE(1,A5)\t2",
                "1004\tTrue",
                "1004\t2",
            ]
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
    }

    #[test]
    fn vba_reports_live_spill_areas_and_rejects_blocked_spill_addresses() {
        use ibis_doc_model::{Command, SheetCommand};

        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        document
            .execute(vec![Command::Sheet(SheetCommand::SetCells {
                sheet: worksheet,
                edits: vec![
                    ibis_doc_model::CellEdit {
                        row: 1,
                        column: 1,
                        input: ibis_doc_model::CellInput::Formula("SEQUENCE(2,2)".into()),
                    },
                    ibis_doc_model::CellEdit {
                        row: 1,
                        column: 5,
                        input: ibis_doc_model::CellInput::Formula("SEQUENCE(2)".into()),
                    },
                    ibis_doc_model::CellEdit {
                        row: 2,
                        column: 5,
                        input: ibis_doc_model::CellInput::Value(CellValue::Number(91.)),
                    },
                ],
            })])
            .unwrap();
        let baseline = document.undo_len();
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Sub ReadSpills()
    Debug.Print Range("C3").SpillParent.Address, Range("B2").SpillingToRange.Address
    Debug.Print Range("B2:C3").HasSpill, Range("F2:F3").HasSpill, IsNull(Range("A1:C3").HasSpill)
    Debug.Print Range("B2#,F3").Areas(1).Address, IsNull(Range("B2#,F3").HasSpill)
    Dim items As Variant
    items = Range("B2#").Value2
    Debug.Print items(1, 1), items(2, 2)
    On Error Resume Next
    Debug.Print Range("F2#").Address
    Debug.Print Err.Number
    Err.Clear
    Debug.Print Range("B2:C3").SpillParent.Address
    Debug.Print Err.Number
End Sub
"#,
            "ReadSpills",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "$B$2\t$B$2:$C$3",
                "True\tFalse\tTrue",
                "$B$2:$C$3\tTrue",
                "1\t4",
                "1004",
                "1004",
            ]
        );
        assert_eq!(document.undo_len(), baseline);
    }

    #[test]
    fn vba_worksheet_paste_moves_cut_cells_only_after_a_successful_paste() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let mut runner = WorkbookMacro::load(
            r#"
Option Explicit
Sub Stage()
    Range("A1").Value2 = 23
    Range("B1").Formula = "=A1"
    Range("A1").Cut
    Debug.Print Application.CutCopyMode = Excel.xlCut, Range("A1").Value2
End Sub

Sub Land()
    On Error Resume Next
    Range("C1").PasteSpecial
    Debug.Print Err.Number, Application.CutCopyMode = xlCut
    Err.Clear
    On Error GoTo 0
    Range("C1").Select
    ActiveSheet.Paste
    Debug.Print IsEmpty(Range("A1").Value2), Range("B1").Formula, Range("C1").Value2
    Debug.Print Application.CutCopyMode
End Sub

Sub TryStale()
    Range("A1").Value2 = 64
    On Error Resume Next
    ActiveSheet.Paste Destination:=Range("E1")
    Debug.Print Err.Number, Range("A1").Value2, IsEmpty(Range("E1").Value2), Application.CutCopyMode
End Sub
"#,
        )
        .unwrap();
        let stage = runner
            .invoke(&mut document, worksheet, "Stage", &[])
            .unwrap();
        assert_eq!(stage.immediate_output, ["True\t23"]);
        let baseline = document.undo_len();
        let land = runner
            .invoke(&mut document, worksheet, "Land", &[])
            .unwrap();
        assert_eq!(
            land.immediate_output,
            ["1004\tTrue", "True\t=C1\t23", "False"]
        );
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        runner
            .invoke(&mut document, worksheet, "Stage", &[])
            .unwrap();
        let stale = runner
            .invoke(&mut document, worksheet, "TryStale", &[])
            .unwrap();
        assert_eq!(stale.immediate_output, ["1004\t64\tTrue\tFalse"]);
    }

    #[test]
    fn vba_copy_and_paste_special_share_formula_style_and_transpose_rules() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let mut runner = WorkbookMacro::load(
            r#"
Option Explicit
Sub CopyValues()
    Range("A1").Value2 = 5
    Range("B1").Formula = "=A1*2"
    Range("A1").NumberFormat = "0.00"
    Range("A:A").ColumnWidth = 12
    Range("B:B").ColumnWidth = 20
    Range("A1:C1").Copy
    Range("A1").Value2 = 99
End Sub

Sub PasteValues()
    Debug.Print Application.CutCopyMode = Excel.xlCopy
    Range("F3").Value2 = 7
    Range("F1:F3").PasteSpecial Transpose:=True, SkipBlanks:=True, Paste:=Excel.xlPasteValues
    Debug.Print Range("F1").Value2, Range("F2").Value2, Range("F3").Value2
    Range("G1").Value2 = 3
    Range("G1").PasteSpecial Paste:=xlPasteValues, Operation:=xlPasteSpecialOperationAdd
    Debug.Print Range("G1").Value2, Range("H1").Value2
    Range("A1:B1").Copy Destination:=Range("A4")
    Debug.Print Range("A4").Value2, Range("A4").NumberFormat, Range("B4").Formula, Range("B4").Value2
    Range("J1").PasteSpecial xlPasteColumnWidths
    Debug.Print Range("J:J").ColumnWidth = Range("A:A").ColumnWidth, Range("K:K").ColumnWidth = Range("B:B").ColumnWidth
    On Error Resume Next
    Range("XFD1").PasteSpecial Paste:=xlPasteValues
    Debug.Print Err.Number, IsEmpty(Range("XFD1").Value2)
    Err.Clear
    Application.CutCopyMode = False
    Range("J1").PasteSpecial
    Debug.Print Application.CutCopyMode, Err.Number
End Sub
"#,
        )
        .unwrap();
        runner
            .invoke(&mut document, worksheet, "CopyValues", &[])
            .unwrap();
        let baseline = document.undo_len();
        let result = runner
            .invoke(&mut document, worksheet, "PasteValues", &[])
            .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "True",
                "5\t10\t7",
                "8\t10",
                "99\t0.00\t=A4*2\t198",
                "True\tTrue",
                "1004\tTrue",
                "False\t1004"
            ]
        );
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            "Sub Check()\nDebug.Print IsEmpty(Range(\"F1\").Value2), IsEmpty(Range(\"A4\").Value2)\nEnd Sub",
            "Check",
            &[],
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["True\tTrue"]);
    }

    #[test]
    fn vba_cut_moves_hyperlinks_and_retains_unaffected_fragments() {
        use ibis_doc_model::{Command, Hyperlink, SheetCommand};

        let opened = ibis_formats::open(ibis_formats::blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let worksheet = document.presentation().slides[0].id;
        let source = Hyperlink {
            range: super::corners(0, 0, 2, 0),
            target: Some("https://example.com/book.xlsx".into()),
            location: Some("Sheet1!D3".into()),
            tooltip: Some("元のリンク".into()),
            display: Some("明細".into()),
        };
        let destination = Hyperlink {
            range: super::corners(1, 2, 3, 2),
            target: None,
            location: Some("Sheet1!F1".into()),
            tooltip: None,
            display: None,
        };
        document.execute([source.clone(), destination.clone()].into_iter().map(|link| {
            Command::Sheet(SheetCommand::SetHyperlink {
                sheet: worksheet, range: link.range, link: Some(link),
            })
        }).collect()).unwrap();
        let result = run_workbook_macro(
            &mut document, worksheet, r#"
Sub MoveLink()
    Range("A1:B2").Cut Destination:=Range("B2")
    Debug.Print Range("A1").Hyperlinks.Count, Range("A3").Hyperlinks.Count, Range("C2").Hyperlinks.Count
    Debug.Print Range("B2").Hyperlinks(1).Address, Range("B3").Hyperlinks(1).SubAddress, Range("B2").Hyperlinks(1).TextToDisplay
End Sub"#, "MoveLink", &[],
        ).unwrap();
        assert_eq!(result.immediate_output, ["0\t1\t0", "https://example.com/book.xlsx\tSheet1!D3\t明細"]);
        let expected = [
            Hyperlink {range: super::corners(2, 0, 2, 0), ..source.clone()},
            Hyperlink {range: super::corners(1, 1, 2, 1), ..source.clone()},
            Hyperlink {range: super::corners(3, 2, 3, 2), ..destination.clone()},
        ];
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(sheet.hyperlinks, expected);
        let bytes = opened.source.save(document.presentation(), Default::default()).unwrap();
        let reopened = ibis_formats::open(bytes).unwrap();
        assert_eq!(sheet_of_slide(&reopened.presentation.slides[0]).unwrap().hyperlinks, expected);
        assert!(document.undo());
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(sheet.hyperlinks, [source, destination]);
    }

    #[test]
    fn vba_cuts_cells_in_place_and_retargets_formula_and_change_ranges() {
        use super::{WorkbookEventRuntime, WorkbookExecution};
        use std::collections::BTreeMap;

        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Sub Setup()
    Range("A1").Value2 = 40
    Range("A2").Formula = "=A1+2"
    Range("B1").Formula = "=$A$2"
    Range("A1").NumberFormat = "0.00"
End Sub
"#,
            "Setup",
            &[],
        )
        .unwrap();
        let mut runner = WorkbookMacro::load(
            r#"
Sub Main()
    On Error Resume Next
    Range("A1:A2").Cut Destination:=Range("D1:E1")
    Debug.Print Err.Number, Range("A1").Value2
    Err.Clear
    Range("A1:A2").Cut Range("D1048576")
    Debug.Print Err.Number, Range("A1").Value2
    Err.Clear
    On Error GoTo 0
    Range("A1:A2").Cut Destination:=Range("D1")
    Debug.Print IsEmpty(Range("A1").Value2), Range("D1").NumberFormat
    Debug.Print Range("B1").Formula, Range("D2").Formula, Range("D2").Value2
    Range("D1:D2").Cut Range("D1")
End Sub
"#,
        )
        .unwrap();
        let mut sheets = BTreeMap::from([(
            worksheet,
            WorkbookMacro::load(
                "Private Sub Worksheet_Change(ByVal Target As Range)\nDebug.Print Target.Areas.Count, Target.Address\nEnd Sub",
            )
            .unwrap(),
        )]);
        let mut runtime = WorkbookEventRuntime::default();
        let baseline = document.undo_len();
        let result = runtime
            .dispatch(
                &mut document,
                worksheet,
                WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure: "Main",
                    form: None,
                    arguments: &mut [],
                },
                &mut sheets,
                None,
                &mut true,
            )
            .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "1004\t40",
                "1004\t40",
                "2\t$A$1:$A$2,$D$1:$D$2",
                "True\t0.00",
                "=$D$2\t=D1+2\t42",
            ]
        );
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            "Sub Check()\nDebug.Print Range(\"A2\").Value2, Range(\"B1\").Formula, IsEmpty(Range(\"D1\").Value2)\nEnd Sub",
            "Check",
            &[],
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["42\t=$A$2\tTrue"]);
    }

    #[test]
    fn vba_merges_rows_and_disjoint_areas_with_safe_data_loss_and_undo() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        run_workbook_macro(
            &mut document,
            worksheet,
            "Sub Setup()\nRange(\"A1:C1\").Value2 = Array(10, 20, 30)\nRange(\"A2\") = 40\nEnd Sub",
            "Setup",
            &[],
        )
        .unwrap();
        let baseline = document.undo_len();
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Sub Check()
    On Error Resume Next
    Range("A1:C2").Merge Across:=True
    Debug.Print Err.Number, Range("B1").Value2, Range("A2").MergeCells
    Err.Clear
    On Error GoTo 0
    Application.DisplayAlerts = False
    Range("A1:C2").Merge Across:=True
    Debug.Print Range("B1").MergeArea.Address, Range("C2").MergeArea.Address
    Debug.Print Range("A1:C2").MergeCells, IsNull(Range("A1:D2").MergeCells), Range("D1").MergeCells
    Debug.Print Range("A1").Value2, IsEmpty(Range("B1").Value2), Range("A2").Value2
    On Error Resume Next
    Range("B1:D1").Merge
    Debug.Print Err.Number, Range("B1").MergeArea.Address
    Err.Clear
    On Error GoTo 0
    Range("B2").MergeArea.UnMerge
    Range("E1:F1,E3:F3").MergeCells = True
    Debug.Print Range("A2").MergeCells, Range("E1:F1,E3:F3").MergeCells
    Range("E1:F1,E3:F3").MergeCells = False
    Debug.Print Range("E1:F1,E3:F3").MergeCells
    ActiveSheet.Protect
    On Error Resume Next
    Range("A1:C1").UnMerge
    Debug.Print Err.Number, Range("A1").MergeCells
    Err.Clear
    ActiveSheet.Unprotect
End Sub
"#,
            "Check",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "1004\t20\tFalse",
                "$A$1:$C$1\t$A$2:$C$2",
                "True\tTrue\tFalse",
                "10\tTrue\t40",
                "1004\t$A$1:$C$1",
                "False\tTrue",
                "False",
                "1004\tTrue",
            ]
        );
        assert_eq!(document.undo_len(), baseline + 1);
        assert!(document.undo());
        let result = run_workbook_macro(
            &mut document,
            worksheet,
            "Sub ReadCell()\nDebug.Print Range(\"B1\").Value2, Range(\"A1:C2\").MergeCells\nEnd Sub",
            "ReadCell",
            &[],
        )
        .unwrap();
        assert_eq!(result.immediate_output, ["20\tFalse"]);
    }

    #[test]
    fn independent_vba_reports_merged_areas_from_the_sheet_geometry() {
        use super::corners;
        use ibis_doc_model::{Command, SheetCommand};

        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        workbook
            .execute(vec![Command::Sheet(SheetCommand::Merge {
                sheet: id,
                range: corners(1, 1, 2, 2),
                center: false,
            })])
            .unwrap();
        let source = r#"
Sub Run()
    Debug.Print Range("C3").MergeArea.Address, Range("D4").MergeArea.Address
    Range("C3").MergeArea.Cells(1, 1).Value2 = "merged value"
    Debug.Print Range("B2").Value2
    On Error Resume Next
    Debug.Print Range("B2:C3").MergeArea.Address
    Debug.Print Err.Number
    Err.Clear
    Debug.Print Range("A1,D4").MergeArea.Address
    Debug.Print Err.Number
    Err.Clear
    Range("C3").Value2 = "invalid covered write"
    Debug.Print Err.Number, Range("B2").Value2
End Sub
"#;
        assert_eq!(
            run_workbook_macro(&mut workbook, id, source, "Run", &[])
                .unwrap()
                .immediate_output,
            [
                "$B$2:$C$3\t$D$4",
                "merged value",
                "1004",
                "1004",
                "1004\tmerged value"
            ]
        );
        assert_eq!(workbook.undo_len(), 2);
    }

    #[test]
    fn independent_vba_worksheet_intersect_returns_nothing_for_disjoint_ranges() {
        let mut workbook = Document::new(blank(Kind::Workbook));
        let id = workbook.presentation().slides[0].id;
        let source = r#"
Sub Run()
    Dim overlap As Range
    Set overlap = Intersect(Range("A1:C4"), Range("B3:D5"), , Range("A4:D5"))
    Debug.Print overlap.Address
    Set overlap = Intersect(Range("C1"), Range("D1"))
    Debug.Print overlap Is Nothing
End Sub
"#;
        let result = run_workbook_macro(&mut workbook, id, source, "Run", &[]).unwrap();
        assert_eq!(result.immediate_output, ["$B$4:$C$4", "True"]);
        assert_eq!(workbook.undo_len(), 0);
    }
}
