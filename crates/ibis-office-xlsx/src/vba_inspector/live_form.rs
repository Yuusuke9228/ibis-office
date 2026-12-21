// SPDX-License-Identifier: AGPL-3.0-only

//! Preview a UserForm with an independent VBA session and live procedure handlers.

use std::cell::{Cell, RefCell};
use std::collections::VecDeque;
use std::rc::Rc;
use std::sync::{Arc, atomic::{AtomicI16, Ordering}};
use std::time::Duration;

use gpui_kit::base::ElementExt as _;
use gpui_kit::component::button::ButtonVariants as _;
use gpui_kit::component::input::{
    AnyInputState, Backspace, Escape as InputEscape, Input, InputEvent, InputState, Textarea, TextareaState,
};
use gpui_kit::component::radio::Radio;
use gpui_kit::component::slider::{Slider, SliderEvent, SliderState};
use gpui_kit::component::{h_flex, v_flex};
use gpui_kit::component::{ActiveTheme as _, Disableable as _, Root};
use gpui_kit::prelude::FluentBuilder as _;
use gpui_kit::*;

use super::WorkbookEvents;
use crate::ext::*;
use crate::shell::chrome::dropdown::{ItemContent, ListWidth};
use crate::shell::chrome::{
    ActionButtonKind, ActionDefinition, Dropdown, DropdownItem, Shown, SidebarPanel,
    action_bar, action_button, primary_button,
};
use crate::shell::dialog::SubmitType;
use crate::shell::editor::BaseEditor;
use crate::shell::i18n::text;
use crate::shell::icons::Material;
use crate::vba_host::{
    BoundFormInput, ControlKind, FormControlState, FormFocusSelection, FormPicture,
    ListSelectionGesture, RuntimeForm, TextEditing, WorkbookEventRuntime, WorkbookExecution,
    WorkbookMacro, form_tab_accelerator,
};

pub(crate) struct LiveForm {
    model: RuntimeForm,
    runner: WorkbookMacro,
    worksheet: ibis_doc_model::SlideId,
    inputs: Vec<Option<FormInput>>,
    scrollbars: Vec<Option<Entity<SliderState>>>,
    step_repeat: Option<Task<()>>,
    scroll_drag: Option<(usize, i32)>,
    _subscriptions: Vec<Subscription>,
    message: String,
    combo_edit: Option<(usize, String)>,
    workbook_events_enabled: bool,
    pointer_capture: Option<(PointerTarget, i16)>,
    control_focus: Vec<Option<FocusHandle>>,
    command_release: Option<(i16, Option<usize>)>,
}

struct FormInput {
    single: Entity<InputState>,
    multiline: Option<Entity<TextareaState>>,
    wraps: Cell<bool>,
}

impl FormInput {
    fn update_mask(&self, masked: bool, window: &mut Window, cx: &mut App) {
        if self.single.read(cx).presentation().is_masked() != masked {
            self.single.update(cx, |input, cx| input.set_masked(masked, window, cx));
        }
        if let Some(textarea) = &self.multiline
            && textarea.read(cx).presentation().is_masked() != masked
        {
            textarea.update(cx, |input, cx| input.toggle_masked(window, cx));
        }
    }

    fn active(&self, multiline: bool) -> AnyInputState {
        if multiline && let Some(input) = &self.multiline {
            return input.clone().into();
        }
        self.single.clone().into()
    }

    fn selection_input(&self, kind: ControlKind, editing: &TextEditing, mode: FormFocusSelection) -> Option<AnyInputState> {
        (kind.supports_text_key_press()
            && (mode != FormFocusSelection::Tab || !editing.recall_selection))
            .then(|| self.active(editing.multiline))
    }
}

fn form_selection_input(
    model: &RuntimeForm, inputs: &[Option<FormInput>], index: usize, mode: FormFocusSelection,
) -> Option<AnyInputState> {
    let control = model.controls.get(index)?;
    inputs.get(index)?.as_ref()?.selection_input(control.kind, &control.editing, mode)
}

fn apply_form_input_selection(input: Option<AnyInputState>, mode: FormFocusSelection, cx: &mut App) {
    let Some(input) = input else { return };
    let range = |text: &str| match mode {
        FormFocusSelection::Tab => 0..text.len(),
        FormFocusSelection::End => text.len()..text.len(),
        FormFocusSelection::EditRange { start, end } => text.floor_char_boundary(start.min(text.len()))
            ..text.floor_char_boundary(end.min(text.len())),
    };
    if let Some(state) = input.as_input() {
        state.update(cx, |state, cx| state.set_selected_range(range(state.value().as_str()), cx));
    } else if let Some(state) = input.as_textarea() {
        state.update(cx, |state, cx| state.set_selected_range(range(state.value().as_str()), cx));
    }
}

pub(crate) fn normalized_lines(text: &str) -> String {
    text.replace("\r\n", "\n").replace('\r', "\n")
}

fn form_text_wants_tab(editing: &TextEditing, key: &Keystroke) -> bool {
    editing.multiline && editing.tab_key_behavior && key.key == "tab"
        && !key.modifiers.shift && !key.modifiers.alt
}

fn replace_form_input(input: &AnyInputState, character: char, window: &mut Window, cx: &mut App) {
    use gpui_kit::EntityInputHandler as _;
    let mut buffer = [0; 4];
    let text = character.encode_utf8(&mut buffer);
    if let Some(input) = input.as_input() {
        input.update(cx, |state, cx| {
            state.replace_text_in_range(None, text, window, cx)
        });
    } else if let Some(input) = input.as_textarea() {
        input.update(cx, |state, cx| {
            state.replace_text_in_range(None, text, window, cx)
        });
    }
}

pub(crate) enum ControlAction {
    Click,
    Accelerator { click: bool },
    Text(String),
    CancelEdit,
    SelectListRow(usize, ListSelectionGesture),
    SearchList(char),
    SelectFocusedListRow(ListSelectionGesture),
    MoveListFocus {
        forward: bool,
        boundary: bool,
        gesture: ListSelectionGesture,
    },
    NavigateTabs { forward: bool, boundary: bool },
    NavigateOption { forward: bool },
    ScrollBoundary { end: bool },
    SelectTab {
        row: usize,
        focus: bool,
    },
    Step {
        forward: bool,
        page: bool,
    },
    Scroll(f32),
    ReleaseScroll,
}

impl ControlAction {
    pub(crate) fn bound_numeric_input(
        &self,
        index: usize,
        control: &crate::vba_host::RuntimeControl,
        drag: &mut Option<(usize, i32)>,
    ) -> Option<BoundFormInput> {
        let ControlKind::Numeric(settings) = control.kind else { return None };
        let current = control.numeric_value();
        let (next, event) = match *self {
            Self::Step { forward, page } => {
                let amount = if page { settings.large_change.unwrap_or(settings.small_change) }
                    else { settings.small_change };
                let event = if settings.large_change.is_none() {
                    Some(if forward { "SpinUp" } else { "SpinDown" })
                } else { None };
                (settings.offset(current, amount, forward), event)
            }
            Self::ScrollBoundary { end } if settings.large_change.is_some() => {
                (if end { settings.max } else { settings.min }, None)
            }
            Self::Scroll(fraction) if settings.large_change.is_some() && fraction.is_finite() => {
                let next = settings.position(fraction);
                if next != current && !control.editing.locked {
                    drag.get_or_insert((index, current));
                }
                (next, Some("Scroll"))
            }
            _ => return None,
        };
        Some(BoundFormInput::Numeric(next, event))
    }

    // Resolve after KeyDown so a handler can disable, move or remove
    // an option. TabStop controls entry into a group, not arrow navigation.
    pub(crate) fn option_target(model: &RuntimeForm, index: usize, forward: bool) -> Option<usize> {
        let origin = model.controls.get(index)?;
        if origin.kind != ControlKind::OptionButton || !model.control_enabled(index) {
            return None;
        }
        let order = |i: usize| {
            let tab = model.controls[i].tab_index;
            (tab < 0, tab, i)
        };
        let here = order(index);
        model.controls.iter().enumerate().filter(|(i, control)| {
            *i != index && control.kind == ControlKind::OptionButton
                && control.parent == origin.parent && control.group.eq_ignore_ascii_case(&origin.group)
                && model.control_enabled(*i)
        }).map(|(i, _)| i).min_by_key(|&i| {
            let at = order(i);
            if forward { (at < here, Some(at), None) }
            else { (at > here, None, Some(std::cmp::Reverse(at))) }
        })
    }

    pub(crate) fn list_character(&self) -> Option<char> {
        match self {
            Self::SearchList(character) => Some(*character),
            Self::SelectFocusedListRow(_) => Some(' '),
            _ => None,
        }
    }

    pub(crate) fn after_list_press(self, code: i16) -> Option<Self> {
        let character = char::from_u32(u32::from(code as u16))?;
        match self {
            Self::SelectFocusedListRow(_) if character == ' ' => Some(self),
            Self::SelectFocusedListRow(_) | Self::SearchList(_) if !character.is_control() => {
                Some(Self::SearchList(character))
            }
            _ => None,
        }
    }

    // Resolve shortcuts before either the ControlSource or local edit path runs.
    pub(crate) fn resolve_shortcut(&mut self, model: &mut RuntimeForm, index: usize) -> bool {
        if let Self::NavigateTabs { forward, boundary } = *self {
            // KeyDown may have changed the active page or disabled a tab.
            let Some(tabs) = model.controls.get(index).and_then(|control| control.tabs.as_ref())
            else { return false };
            if tabs.style == 2 {
                return false;
            }
            let mut available = tabs.items.iter().enumerate().filter_map(|(row, tab)| {
                (tab.enabled && tab.visible).then_some(row)
            });
            let target = match (boundary, forward) {
                (true, false) => available.next(),
                (true, true) => available.next_back(),
                (false, true) => available.find(|&row| row as i32 > tabs.selected),
                (false, false) => available.rfind(|&row| (row as i32) < tabs.selected),
            };
            let Some(row) = target else { return false };
            *self = Self::SelectTab { row, focus: false };
        }
        if let Self::Accelerator { click } = self {
            if !model.request_control_focus(index) || !*click {
                return false;
            }
            *self = Self::Click;
        }
        true
    }
}

pub(crate) enum ModalFormAction {
    Presented,
    WindowActivated,
    Close,
    Unavailable,
    QueueOverflow,
    ScrollViewport { parent: Option<usize>, actions: [i32; 2], delta: [f64; 2] },
    PositionViewport { parent: Option<usize>, axis: usize, fraction: f64 },
    KeyUp { control: Option<usize>, code: i16, shift: i16, after_tab_navigation: bool },
    KeyInput { control: Option<usize>, code: i16, shift: Option<i16>, result: Arc<AtomicI16> },
    SelectionKey { index: usize, code: i16, shift: i16, action: ControlAction },
    TabKey { focused: Option<usize>, shift: i16 },
    TextKey(ModalTextKey),
    Control(usize, ControlAction),
    Focus(usize),
    FocusedControl {
        index: usize,
        action: ControlAction,
        focus: Option<usize>,
    },
    Pointer {
        procedure: String,
        arguments: PointerArguments,
        moving: bool,
    },
}

pub(crate) struct ModalTextKey {
    pub(crate) down: Option<(i16, i16)>,
    pub(crate) index: usize,
    pub(crate) code: i16,
    pub(crate) previous: String,
    pub(crate) selection: std::ops::Range<usize>,
}

#[derive(Clone, Copy)]
struct PointerTarget {
    control: Option<usize>,
    tab: Option<i32>,
    origin: Point<Pixels>,
}

#[derive(Clone, Copy)]
enum PointerPhase {
    Down(i16),
    Move,
    Up(i16),
}

#[derive(Clone, Copy)]
struct PointerInput {
    position: Point<Pixels>,
    modifiers: Modifiers,
}

type ControlBounds = Rc<Cell<Option<(Point<Pixels>, Bounds<Pixels>)>>>;

#[derive(Default)]
struct PointerLayout {
    surface: Cell<Option<Bounds<Pixels>>>,
    controls: RefCell<Vec<(usize, Option<i32>, ControlBounds)>>,
}

impl PointerLayout {
    fn track(&self, control: usize, tab: Option<i32>) -> ControlBounds {
        let bounds = Rc::new(Cell::new(None));
        self.controls
            .borrow_mut()
            .push((control, tab, Rc::clone(&bounds)));
        bounds
    }

    fn target(&self, position: Point<Pixels>) -> Option<PointerTarget> {
        let surface = self.surface.get()?;
        if !surface.contains(&position) {
            return None;
        }
        let matched = self
            .controls
            .borrow()
            .iter()
            .rev()
            .find_map(|(index, tab, bounds)| {
                let (origin, clip) = bounds.get()?;
                clip.contains(&position).then_some(PointerTarget {
                    control: Some(*index),
                    tab: *tab,
                    origin,
                })
            });
        matched.or(Some(PointerTarget {
            control: None,
            tab: None,
            origin: surface.origin,
        }))
    }
}

fn step_repeat_interval(delay: i32, first: bool) -> Duration {
    // A zero interval still needs to yield to the window event loop.
    let millis = u64::from(delay.max(1) as u32);
    Duration::from_millis(if first { millis * 5 } else { millis })
}

fn forms_mouse_button(button: MouseButton) -> Option<i16> {
    match button {
        MouseButton::Left => Some(1),
        MouseButton::Right => Some(2),
        MouseButton::Middle => Some(4),
        _ => None,
    }
}

fn forms_shift_state(modifiers: Modifiers) -> i16 {
    i16::from(modifiers.shift)
        | (i16::from(modifiers.control) << 1)
        | (i16::from(modifiers.alt) << 2)
}

fn forms_key_code(key: &str) -> Option<i16> {
    if let [byte] = key.as_bytes()
        && byte.is_ascii_alphanumeric()
    {
        return Some(i16::from(byte.to_ascii_uppercase()));
    }
    if let Some(digits) = key.strip_prefix("numpad")
        && let [digit @ b'0'..=b'9'] = digits.as_bytes()
    {
        return Some(96 + i16::from(digit - b'0'));
    }
    if let Some(digits) = key.strip_prefix('f')
        && !digits.starts_with('0')
        && digits.bytes().all(|byte| byte.is_ascii_digit())
        && let Ok(function @ 1..=24) = digits.parse::<i16>()
    {
        return Some(111 + function);
    }
    Some(match key {
        "cancel" => 3,
        "backspace" => 8,
        "tab" => 9,
        "clear" => 12,
        "enter" | "numpadenter" => 13,
        "shift" => 16,
        "control" => 17,
        "alt" => 18,
        "pause" => 19,
        "capslock" => 20,
        "escape" => 27,
        "space" | " " => 32,
        "pageup" => 33,
        "pagedown" => 34,
        "end" => 35,
        "home" => 36,
        "left" => 37,
        "up" => 38,
        "right" => 39,
        "down" => 40,
        "select" => 41,
        "print" => 42,
        "execute" => 43,
        "printscreen" => 44,
        "insert" => 45,
        "delete" => 46,
        "help" => 47,
        "numpadmultiply" => 106,
        "numpadadd" => 107,
        "numpadseparator" => 108,
        "numpadsubtract" => 109,
        "numpaddecimal" => 110,
        "numpaddivide" => 111,
        "numlock" => 144,
        "scrolllock" => 145,
        ";" => 186,
        "=" => 187,
        "," => 188,
        "-" => 189,
        "." => 190,
        "/" => 191,
        "`" => 192,
        "[" => 219,
        "\\" => 220,
        "]" => 221,
        "'" => 222,
        _ => return None,
    })
}

fn forms_character(key: &Keystroke) -> Option<i16> {
    match key.key.as_str() {
        "backspace" => return Some(8),
        "escape" => return Some(27),
        "tab" | "enter" | "numpadenter" | "delete" | "left" | "right" | "up" | "down" => return None,
        _ => {}
    }
    if key.modifiers.control && !key.modifiers.alt {
        return match key.key.as_bytes() {
            [byte] if byte.is_ascii_alphabetic() => Some(i16::from(byte.to_ascii_uppercase() - b'@')),
            [byte @ b'['..=b'_'] => Some(i16::from(byte - b'@')),
            _ => None,
        };
    }
    encode_form_character(key.key_char.as_deref()?, form_code_page())
}

fn form_code_page() -> u16 {
    struct Keyboard;
    impl ibis_vba::Host for Keyboard {}
    ibis_vba::Host::ansi_code_page(&Keyboard)
}

// Leave IME composition and multi-byte input to the native text widget.
// A KeyPress substitution must round-trip through the active ANSI page.
fn encode_form_character(text: &str, page: u16) -> Option<i16> {
    if let [byte @ 32..=126] = text.as_bytes() {
        return Some(i16::from(*byte));
    }
    if text.chars().count() != 1 { return None }
    let encoding = codepage::to_encoding_no_replacement(page)?;
    let (bytes, _, failed) = encoding.encode(text);
    let [byte] = bytes.as_ref() else { return None };
    let code = i16::from(*byte);
    (!failed && decode_form_character(code, page)? == text.chars().next()?).then_some(code)
}

fn decode_form_character(code: i16, page: u16) -> Option<char> {
    let byte = u8::try_from(code).ok()?;
    if byte.is_ascii() {
        return (32..=126).contains(&byte).then_some(char::from(byte));
    }
    let encoding = codepage::to_encoding_no_replacement(page)?;
    let bytes = [byte];
    let decoded = encoding.decode_without_bom_handling_and_without_replacement(&bytes)?;
    let mut chars = decoded.chars();
    let ch = chars.next()?;
    (!ch.is_control() && chars.next().is_none()).then_some(ch)
}

pub(crate) fn form_text_character(code: i16) -> Option<char> {
    decode_form_character(code, form_code_page())
}

pub(crate) fn form_text_key_code(code: i16) -> bool {
    code == 8 || form_text_character(code).is_some()
}

fn accelerator_key(key: &Keystroke) -> Option<char> {
    if !key.modifiers.alt || key.modifiers.control || key.modifiers.platform {
        return None;
    }
    let mut characters = key.key.chars();
    let letter = characters.next()?;
    characters.next().is_none().then_some(letter)
}

fn tab_accelerator_target(form: &RuntimeForm, key: &Keystroke) -> Option<(usize, usize)> {
    let letter = accelerator_key(key)?;
    form
        .controls
        .iter()
        .enumerate()
        .find_map(|(index, control)| {
            let tabs = control.tabs.as_ref()?;
            if tabs.style == 2 || !form.control_enabled(index) {
                return None;
            }
            tabs.items
                .iter()
                .position(|tab| {
                    tab.visible
                        && tab.enabled
                        && form_tab_accelerator(&tab.accelerator)
                            .and_then(|value| value.chars().next())
                            .is_some_and(|character| {
                                character.to_lowercase().eq(letter.to_lowercase())
                            })
                })
                .map(|row| (index, row))
        })
}

fn form_accelerator_action(form: &RuntimeForm, key: &Keystroke) -> Option<(usize, ControlAction)> {
    let letter = accelerator_key(key)?;
    let controls = form.controls.iter().enumerate().filter(|(index, control)| {
        char::from_u32(u32::from(control.editing.accelerator))
            .is_some_and(|character| character.to_lowercase().eq(letter.to_lowercase()))
            && form.control_enabled(*index)
    });
    for (index, control) in controls {
        match control.kind {
            ControlKind::Button(_) | ControlKind::CheckBox | ControlKind::OptionButton
            | ControlKind::ToggleButton => return Some((index, ControlAction::Accelerator { click: true })),
            ControlKind::Label => {
                if let Some(target) = form_tab_target(form, Some(index), false) {
                    return Some((target, ControlAction::Accelerator { click: false }));
                }
            }
            _ => {}
        }
    }
    tab_accelerator_target(form, key).map(|(index, row)| {
        (index, ControlAction::SelectTab { row, focus: true })
    })
}

fn tab_accelerator_range(caption: &str, accelerator: &str) -> Option<std::ops::Range<usize>> {
    let accelerator = form_tab_accelerator(accelerator)?.chars().next()?;
    accelerator_range(caption, accelerator)
}

fn accelerator_range(caption: &str, accelerator: char) -> Option<std::ops::Range<usize>> {
    caption.char_indices().find_map(|(offset, character)| {
        character
            .to_lowercase()
            .eq(accelerator.to_lowercase())
            .then_some(offset..offset + character.len_utf8())
    })
}

fn accelerated_caption(caption: &str, accelerator: u16) -> StyledText {
    let styled = StyledText::new(caption.to_owned());
    if let Some(range) = char::from_u32(u32::from(accelerator))
        .and_then(|key| accelerator_range(caption, key))
    {
        styled.with_highlights([(range, accelerator_highlight())])
    } else {
        styled
    }
}

fn accelerator_highlight() -> HighlightStyle {
    HighlightStyle {
        underline: Some(UnderlineStyle {
            thickness: px(1.),
            color: None,
            wavy: false,
        }),
        ..Default::default()
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum KeyAction {
    Continue,
    Suppress,
    Insert(char),
}

fn route_pointer(
    capture: &mut Option<(PointerTarget, i16)>,
    hovered: Option<PointerTarget>,
    phase: PointerPhase,
) -> Option<(PointerTarget, &'static str, i16)> {
    match phase {
        PointerPhase::Down(button) => {
            let (target, held) = (*capture)
                .or_else(|| hovered.map(|target| (target, 0)))?;
            *capture = Some((target, held | button));
            Some((target, "MouseDown", button))
        }
        PointerPhase::Up(button) => {
            let (target, held) = (*capture)?;
            if held & button == 0 {
                return None;
            }
            let remaining = held & !button;
            *capture = (remaining != 0).then_some((target, remaining));
            Some((target, "MouseUp", button))
        }
        PointerPhase::Move => {
            let (target, held) = (*capture)
                .or_else(|| hovered.map(|target| (target, 0)))?;
            Some((target, "MouseMove", held))
        }
    }
}

fn pointer_procedure(model: &RuntimeForm, target: PointerTarget, suffix: &str) -> Option<String> {
    let name = if let Some(index) = target.control {
        let control = model.controls.get(index)?;
        if !model.control_enabled(index) || control.kind == ControlKind::Page {
            return None;
        }
        control.name.as_str()
    } else {
        "UserForm"
    };
    Some(format!("{name}_{suffix}"))
}

#[derive(Debug)]
pub(crate) struct PointerArguments {
    pub(super) tab: Option<i32>,
    pub(super) button: i16,
    pub(super) shift: i16,
    pub(super) x: f32,
    pub(super) y: f32,
}

impl PointerArguments {
    pub(crate) fn into_values(self) -> Vec<ibis_vba::Value> {
        use ibis_vba::Value;
        let mut arguments: Vec<_> = self.tab.map(Value::Long).into_iter().collect();
        arguments.extend([
            Value::Integer(self.button),
            Value::Integer(self.shift),
            Value::Single(self.x),
            Value::Single(self.y),
        ]);
        arguments
    }
}

fn pointer_arguments(target: PointerTarget, button: i16, input: PointerInput) -> PointerArguments {
    let local = input.position - target.origin;
    PointerArguments {
        tab: target.tab,
        button,
        shift: forms_shift_state(input.modifiers),
        x: f32::from(local.x) * 0.75,
        y: f32::from(local.y) * 0.75,
    }
}

pub(crate) fn form_tab_target(model: &RuntimeForm, focused: Option<usize>, backwards: bool) -> Option<usize> {
    form_tab_route(model, focused, backwards).0
}

fn form_tab_route(
    model: &RuntimeForm,
    focused: Option<usize>,
    backwards: bool,
) -> (Option<usize>, bool) {
    let focused = focused.filter(|&index| index < model.controls.len());
    // The nearest cycling Frame or Page owns the tab loop of its descendants.
    let container = focused.and_then(|index| {
        std::iter::successors(model.controls[index].parent, |&index| model.controls[index].parent)
            .find(|index| model.visibility.tab_cycles.contains(&Some(*index)))
    });
    let tab_path = |index| {
        let mut path = Vec::new();
        let mut next = Some(index);
        while let Some(index) = next {
            let control: &crate::vba_host::RuntimeControl = &model.controls[index];
            path.push((control.tab_index < 0, control.tab_index, index));
            next = control.parent;
        }
        path.reverse();
        path
    };
    let mut order: Vec<_> = model
        .controls
        .iter()
        .enumerate()
        .filter(|(index, control)| {
            control.tab_index >= 0
                && control.kind.can_take_focus()
                && control.kind != ControlKind::Frame
                && model.control_enabled(*index)
        })
        .filter_map(|(index, _)| {
            let path = tab_path(index);
            if container.is_some_and(|container| !path.iter().any(|&(_, _, index)| index == container)) {
                return None;
            }
            Some((path, index))
        })
        .collect();
    order.sort_unstable();
    if backwards {
        order.reverse();
    }
    let start = focused
        .map_or(0, |focus| {
            let path = tab_path(focus);
            order.partition_point(|(candidate, _)| {
                if backwards { candidate >= &path } else { candidate <= &path }
            })
        });
    let next_tabbable = |order: &[(Vec<_>, usize)]| {
        order.iter().find_map(|(_, index)| model.controls[*index].tab_stop.then_some(*index))
    };
    if let Some(target) = next_tabbable(&order[start..]) {
        return (Some(target), false);
    }
    let can_leave = focused.is_some()
        && container.is_none()
        && !model.visibility.tab_cycles.contains(&None);
    (next_tabbable(&order[..start]), can_leave)
}

fn form_command_button(model: &RuntimeForm, key: &str, focused: Option<usize>) -> Option<usize> {
    if key == "enter"
        && let Some(index) = focused
        && model.control_enabled(index)
        && matches!(model.controls[index].kind, ControlKind::Button(_))
    {
        return Some(index);
    }
    model
        .controls
        .iter()
        .enumerate()
        .find_map(|(index, control)| {
            let ControlKind::Button(keys) = control.kind else {
                return None;
            };
            let assigned = match key {
                "enter" => keys.default,
                "escape" => keys.cancel,
                _ => false,
            };
            (assigned && model.control_enabled(index)).then_some(index)
        })
}

impl LiveForm {
    fn sync_control_focus(&mut self, cx: &App) {
        for control in &self.model.controls[self.control_focus.len()..] {
            self.control_focus.push(
                (control.input_text().is_none() && control.kind.can_take_focus())
                    .then(|| cx.focus_handle()),
            );
        }
    }

    fn sync_control_widgets(&mut self, window: &mut Window, cx: &mut Context<BaseEditor>) {
        self.sync_control_focus(cx);
        append_control_widgets(&self.model, &mut self.inputs, &mut self.scrollbars, &mut self._subscriptions, window, cx);
        for (control, input) in self.model.controls.iter().zip(&self.inputs) {
            if let Some(input) = input {
                input.update_mask(control.editing.password_char != 0, window, cx);
            }
        }
    }

    fn control_focus_at(&self, index: usize, cx: &App) -> Option<FocusHandle> {
        if let Some(Some(input)) = self.inputs.get(index) {
            return Some(
                input
                    .active(self.model.controls[index].editing.multiline)
                    .focus_handle(cx),
            );
        }
        self.control_focus.get(index).and_then(Clone::clone)
    }

    fn focused_control(&self, window: &Window, cx: &App) -> Option<usize> {
        (0..self.model.controls.len()).find(|&index| {
            self.control_focus_at(index, cx)
                .is_some_and(|handle| handle.is_focused(window))
        })
    }

    fn sync_active_control(&mut self, window: &Window, cx: &App) {
        self.model
            .observe_control_focus(self.focused_control(window, cx));
    }

    fn take_requested_focus(&mut self, cx: &mut App) -> Option<(usize, FocusHandle)> {
        let (index, selection) = self.model.take_requested_focus_with_selection()?;
        if let Some(mode) = selection {
            let input = form_selection_input(&self.model, &self.inputs, index, mode);
            apply_form_input_selection(input, mode, cx);
        }
        Some((index, self.control_focus_at(index, cx)?))
    }

    fn tab_target(&self, focused: Option<usize>, backwards: bool) -> Option<usize> {
        form_tab_target(&self.model, focused, backwards)
    }

    fn command_for_key(&self, key: &str, focused: Option<usize>) -> Option<usize> {
        form_command_button(&self.model, key, focused)
    }

    fn route_pointer(
        &mut self, hovered: Option<PointerTarget>, phase: PointerPhase,
    ) -> Option<(PointerTarget, &'static str, i16)> {
        route_pointer(&mut self.pointer_capture, hovered, phase)
    }

    fn pointer_procedure(&self, target: PointerTarget, suffix: &str) -> Option<String> {
        pointer_procedure(&self.model, target, suffix).filter(|name| self.runner.has_procedure(name))
    }

    fn fire_pointer(
        &mut self,
        document: &mut ibis_doc_model::Document,
        procedure: &str,
        target: PointerTarget,
        button: i16,
        input: PointerInput,
        events: &mut Option<Box<WorkbookEvents>>,
    ) -> Result<bool, String> {
        let mut arguments = pointer_arguments(target, button, input).into_values();
        self.event_with_arguments(document, procedure, &mut arguments, events)?;
        if self.model.close_requested {
            self.close(document, 1, events)
        } else {
            Ok(false)
        }
    }

    fn key_callback(
        &mut self,
        document: &mut ibis_doc_model::Document,
        name: &str,
        key: i16,
        shift: Option<i16>,
        events: &mut Option<Box<WorkbookEvents>>,
    ) -> Result<i16, String> {
        use ibis_vba::Value;
        if !self.runner.has_procedure(name) {
            return Ok(key);
        }
        let mut arguments = vec![
            self.model
                .begin_key_event(key)
                .map_err(|error| error.message)?,
        ];
        arguments.extend(shift.map(Value::Integer));
        let result = self.event_with_arguments(document, name, &mut arguments, events);
        let result_code = self.model.finish_key_event().unwrap_or(key);
        result.map(|()| result_code)
    }

    fn fire_key(
        &mut self,
        document: &mut ibis_doc_model::Document,
        name: &str,
        key: &Keystroke,
        released: bool,
        events: &mut Option<Box<WorkbookEvents>>,
    ) -> Result<(KeyAction, bool), String> {
        let mut action = KeyAction::Continue;
        if let Some(code) = forms_key_code(&key.key) {
            let event = if released { "KeyUp" } else { "KeyDown" };
            let returned = self.key_callback(
                document,
                &format!("{name}_{event}"),
                code,
                Some(forms_shift_state(key.modifiers)),
                events,
            )?;
            if !released && returned == 0 {
                action = KeyAction::Suppress;
            }
        }
        if !released
            && action == KeyAction::Continue
            && !self.model.close_requested
            && let Some(character) = forms_character(key)
        {
            let returned = self.key_callback(
                document,
                &format!("{name}_KeyPress"),
                character,
                None,
                events,
            )?;
            if returned == 0 {
                action = KeyAction::Suppress;
            } else if returned != character
                && let Some(character) = form_text_character(returned)
            {
                action = KeyAction::Insert(character);
            }
        }
        let closed = self.model.close_requested && self.close(document, 1, events)?;
        Ok((if closed { KeyAction::Suppress } else { action }, closed))
    }

    fn finish_combo_edit(&mut self, next: Option<usize>) -> Result<(), usize> {
        let Some((index, initial)) = &self.combo_edit else {
            return Ok(());
        };
        if next == Some(*index) {
            return Ok(());
        }
        let control = &self.model.controls[*index];
        if control.editing.match_required
            && !control.editing.locked
            && self.model.control_enabled(*index)
            && control.list.as_ref().is_some_and(|list| {
                !list.has_matching_text() && list.text().as_ref() != initial.as_str()
            })
        {
            return Err(*index);
        }
        self.combo_edit = None;
        Ok(())
    }

    fn focus_input(&mut self, index: usize) -> Result<(), usize> {
        self.finish_combo_edit(Some(index))?;
        if self.combo_edit.is_none()
            && let Some(control) = self.model.controls.get(index)
            && matches!(control.kind, ControlKind::ComboBox { editable: true })
            && let Some(initial) = control.input_text()
        {
            self.combo_edit = Some((index, initial.into_owned()));
        }
        Ok(())
    }

    fn event(
        &mut self,
        document: &mut ibis_doc_model::Document,
        name: &str,
        events: &mut Option<Box<WorkbookEvents>>,
    ) -> Result<(), String> {
        self.event_with_arguments(document, name, &mut [], events)
    }

    fn event_with_arguments(
        &mut self,
        document: &mut ibis_doc_model::Document,
        name: &str,
        arguments: &mut [ibis_vba::Value],
        events: &mut Option<Box<WorkbookEvents>>,
    ) -> Result<(), String> {
        if self.runner.has_procedure(name) {
            let result = match events {
                Some(events) => events.runtime.dispatch(
                    document,
                    self.worksheet,
                    WorkbookExecution::Procedure {
                        runner: &mut self.runner,
                        procedure: name,
                        form: Some(&mut self.model),
                        arguments,
                    },
                    &mut events.sheets,
                    events.workbook.as_mut(),
                    &mut events.enabled,
                ),
                None if arguments.is_empty() => self.runner.invoke_form(
                    document,
                    self.worksheet,
                    name,
                    &mut self.model,
                    &mut self.workbook_events_enabled,
                ),
                None => self.runner.invoke_form_with_arguments(
                    document,
                    self.worksheet,
                    name,
                    arguments,
                    &mut self.model,
                    &mut self.workbook_events_enabled,
                ),
            }
            .map_err(|error| error.to_string())?;
            if !result.immediate_output.is_empty() {
                self.message = result.immediate_output.join("\n");
            }
        }
        Ok(())
    }

    fn close(
        &mut self,
        document: &mut ibis_doc_model::Document,
        mode: i16,
        events: &mut Option<Box<WorkbookEvents>>,
    ) -> Result<bool, String> {
        if self.model.abrupt_end {
            return Ok(true);
        }
        if self.runner.has_procedure("UserForm_QueryClose") {
            let cancelled = match events {
                Some(events) => {
                    let mut arguments =
                        [ibis_vba::Value::Integer(0), ibis_vba::Value::Integer(mode)];
                    events
                        .runtime
                        .dispatch(
                            document,
                            self.worksheet,
                            WorkbookExecution::Procedure {
                                runner: &mut self.runner,
                                procedure: "UserForm_QueryClose",
                                form: Some(&mut self.model),
                                arguments: &mut arguments,
                            },
                            &mut events.sheets,
                            events.workbook.as_mut(),
                            &mut events.enabled,
                        )
                        .map_err(|error| error.to_string())?;
                    arguments[0] != ibis_vba::Value::Integer(0)
                }
                None => self
                    .runner
                    .invoke_form_query_close(
                        document,
                        self.worksheet,
                        mode,
                        &mut self.model,
                        &mut self.workbook_events_enabled,
                    )
                    .map_err(|error| error.to_string())?,
            };
            if self.model.abrupt_end {
                return Ok(true);
            }
            if cancelled {
                self.model.close_requested = false;
                return Ok(false);
            }
        }
        self.model.visibility.active = false;
        self.event(document, "UserForm_Terminate", events)?;
        Ok(true)
    }

    fn show(
        &mut self,
        document: &mut ibis_doc_model::Document,
        events: &mut Option<Box<WorkbookEvents>>,
    ) -> Result<bool, String> {
        self.event(document, "UserForm_Initialize", events)?;
        if self.model.close_requested && self.close(document, 1, events)? {
            return Ok(true);
        }
        if self.model.visibility.hide_requested {
            return Ok(false);
        }
        self.activate(document, events)
    }

    fn activate(
        &mut self,
        document: &mut ibis_doc_model::Document,
        events: &mut Option<Box<WorkbookEvents>>,
    ) -> Result<bool, String> {
        self.model.visibility.hide_requested = false;
        self.model.visibility.active = true;
        if self.model.active_control(None).is_none()
            && let Some(first) = self.tab_target(None, false)
        {
            self.model.request_control_focus(first);
        } else if let Some(active) = self.model.active_control(None) {
            self.model.request_control_focus(active);
        }
        self.event(document, "UserForm_Activate", events)?;
        if self.model.close_requested {
            self.close(document, 1, events)
        } else {
            Ok(false)
        }
    }

    fn deactivate_for_hide(
        &mut self,
        document: &mut ibis_doc_model::Document,
        events: &mut Option<Box<WorkbookEvents>>,
    ) -> Result<bool, String> {
        self.step_repeat = None;
        self.scroll_drag = None;
        self.pointer_capture = None;
        self.command_release = None;
        self.model.visibility.page_transitions.clear();
        if !std::mem::take(&mut self.model.visibility.active) {
            return Ok(false);
        }
        self.event(document, "UserForm_Deactivate", events)?;
        if self.model.close_requested {
            self.close(document, 1, events)
        } else {
            Ok(false)
        }
    }

    fn control_action(
        &mut self,
        document: &mut ibis_doc_model::Document,
        index: usize,
        mut action: ControlAction,
        events: &mut Option<Box<WorkbookEvents>>,
    ) -> Result<bool, String> {
        if index >= self.model.controls.len() || !self.model.control_enabled(index) {
            return Ok(false);
        }
        let index = if let ControlAction::NavigateOption { forward } = action {
            let Some(target) = ControlAction::option_target(&self.model, index, forward) else { return Ok(false) };
            action = ControlAction::Accelerator { click: true };
            target
        } else { index };
        if !action.resolve_shortcut(&mut self.model, index) {
            return Ok(false);
        }
        let control = &mut self.model.controls[index];
        if control.editing.locked
            && matches!(
                action,
                ControlAction::Text(_)
                    | ControlAction::SelectListRow(..)
                    | ControlAction::SelectFocusedListRow(_)
            )
        {
            return Ok(false);
        }
        let bound_input = if control.editing.source.is_some() {
            match &mut action {
                ControlAction::Text(text) if control.kind.has_text_value() => {
                    control.editing.limit_user_input(text);
                    Some(BoundFormInput::Text(std::mem::take(text)))
                }
                ControlAction::Click if control.kind.toggles() => {
                    Some(BoundFormInput::Toggle(control.toggle_click_value()))
                }
                other => other.bound_numeric_input(index, control, &mut self.scroll_drag),
            }
        } else {
            None
        };
        if let Some(input) = bound_input {
            let standalone = events
                .is_none()
                .then(|| WorkbookEventRuntime::for_runner(&self.runner));
            let execution = WorkbookExecution::BoundControl {
                runner: &mut self.runner,
                form: &mut self.model,
                index,
                input,
            };
            let result = match events {
                Some(events) => events.runtime.dispatch(
                    document,
                    self.worksheet,
                    execution,
                    &mut events.sheets,
                    events.workbook.as_mut(),
                    &mut events.enabled,
                ),
                None => standalone.expect("standalone preview runtime").dispatch(
                    document,
                    self.worksheet,
                    execution,
                    &mut Default::default(),
                    None,
                    &mut self.workbook_events_enabled,
                ),
            }
            .map_err(|error| error.to_string())?;
            if !result.immediate_output.is_empty() {
                self.message = result.immediate_output.join("\n");
            }
            return if self.model.close_requested {
                self.close(document, 1, events)
            } else {
                Ok(false)
            };
        }
        let Some(FormControlEvents { changed, control: name, action: action_event, index: mut click_index }) =
            apply_control_action(&mut self.model, index, action, &mut self.scroll_drag, &self.combo_edit)
                .map_err(|error| error.message)?
        else {
            return Ok(false);
        };
        for changed in changed {
            let control = &self.model.controls[changed];
            self.event(document, &format!("{}_Change", control.name), events)?;
            if self.model.close_requested {
                break;
            }
        }
        if let Some(event) = action_event
            && !self.model.close_requested
        {
            self.event_with_arguments(
                document,
                &format!("{name}_{event}"),
                click_index.as_mut_slice(),
                events,
            )?;
        }
        if self.model.close_requested {
            self.close(document, 1, events)
        } else {
            Ok(false)
        }
    }
}

fn subscribe_form_input<State: EventEmitter<InputEvent>>(
    input: &Entity<State>,
    window: &Window,
    cx: &mut Context<BaseEditor>,
    on_event: impl Fn(&mut BaseEditor, Entity<State>, InputEvent, &mut Window, &mut Context<BaseEditor>)
        + Copy + 'static,
) -> Subscription {
    let origin = window.window_handle();
    // The worksheet editor owns child form widgets in more than one window.
    cx.subscribe(input, move |_, input, event: &InputEvent, cx| {
        let editor = cx.weak_entity();
        let event = event.clone();
        cx.defer(move |cx| {
            let _ = origin.update(cx, |_, window, cx| {
                editor.update(cx, |editor, cx| on_event(editor, input, event, window, cx))
            });
        });
    })
}

fn append_control_widgets(
    model: &RuntimeForm,
    inputs: &mut Vec<Option<FormInput>>,
    scrollbars: &mut Vec<Option<Entity<SliderState>>>,
    subscriptions: &mut Vec<Subscription>,
    window: &mut Window,
    cx: &mut Context<BaseEditor>,
) {
    for index in inputs.len()..model.controls.len() {
        let control = &model.controls[index];
        let input = control.input_text().map(|initial| {
            let input = cx.new(|cx| {
                let mut state = InputState::new(window, cx).masked(control.editing.password_char != 0);
                state.set_value(initial.as_ref(), window, cx);
                state
            });
            subscriptions.push(subscribe_form_input(
                &input,
                window,
                cx,
                move |editor, input, event, window, cx| match event {
                    InputEvent::Change
                        if !editor.is_sheet_range_pick_target(&input)
                            && editor.inspected_vba_active_text_mode(index, false, window) =>
                    {
                        editor.inspected_vba_form_action(
                            index,
                            ControlAction::Text(input.read(cx).value().to_string()),
                            window,
                            cx,
                        )
                    }
                    InputEvent::Focus if editor.inspected_vba_active_text_mode(index, false, window) => {
                        editor.inspected_vba_form_input_focus(index, true, window, cx)
                    }
                    InputEvent::Blur if editor.inspected_vba_active_text_mode(index, false, window) => {
                        editor.inspected_vba_form_input_focus(index, false, window, cx)
                    }
                    _ => {}
                },
            ));
            let multiline = (control.kind == ControlKind::TextBox).then(|| {
                let textarea = cx.new(|cx| {
                    let mut field = TextareaState::new(window, cx)
                        .soft_wrap(control.editing.caption_wrap.unwrap_or(true));
                    if control.editing.password_char != 0 {
                        field.toggle_masked(window, cx);
                    }
                    field.set_value(normalized_lines(&initial), window, cx);
                    field
                });
                subscriptions.push(subscribe_form_input(
                    &textarea,
                    window,
                    cx,
                    move |editor, textarea, event, window, cx| {
                        if !editor.inspected_vba_active_text_mode(index, true, window) {
                            return;
                        }
                        match event {
                            InputEvent::Change => editor.inspected_vba_form_action(
                                index,
                                ControlAction::Text(
                                    textarea.read(cx).value().replace('\n', "\r\n"),
                                ),
                                window,
                                cx,
                            ),
                            InputEvent::Focus => {
                                editor.inspected_vba_form_input_focus(index, true, window, cx)
                            }
                            InputEvent::Blur => {
                                editor.inspected_vba_form_input_focus(index, false, window, cx)
                            }
                            InputEvent::PressEnter { .. } => {}
                        }
                    },
                ));
                textarea
            });
            FormInput {
                single: input,
                multiline,
                wraps: Cell::new(control.editing.caption_wrap.unwrap_or(true)),
            }
        });
        inputs.push(input);
        let scrollbar = match control.kind {
            ControlKind::Numeric(settings) if settings.large_change.is_some() => {
                let fraction = settings.fraction(control.numeric_value());
                let slider = cx.new(|_| {
                    SliderState::new()
                        .min(0.)
                        .max(1.)
                        .step(0.000_001)
                        .default_value(fraction)
                });
                subscriptions.push(cx.subscribe_in(
                    &slider,
                    window,
                    move |editor, _, event: &SliderEvent, window, cx| {
                        let action = match event {
                            SliderEvent::Change(value) => ControlAction::Scroll(value.start()),
                            SliderEvent::Release(_) => ControlAction::ReleaseScroll,
                        };
                        editor.inspected_vba_form_action(index, action, window, cx);
                    },
                ));
                Some(slider)
            }
            _ => None,
        };
        scrollbars.push(scrollbar);
    }
}

pub(super) struct ModalFormPrompt {
    pub(super) instance: u64,
    model: RuntimeForm,
    native_window: Option<AnyWindowHandle>,
    row_source_problem: Option<String>,
    inputs: Vec<Option<FormInput>>,
    scrollbars: Vec<Option<Entity<SliderState>>>,
    subscriptions: Vec<Subscription>,
    step_repeat: Option<Task<()>>,
    control_focus: Vec<Option<FocusHandle>>,
    response: Option<std::sync::mpsc::Sender<ModalFormAction>>,
    focus: FocusHandle,
    pointer_capture: Option<(PointerTarget, i16)>,
    pending: VecDeque<ModalFormAction>,
    waiting_for_worker: bool,
    enter_release_target: Option<usize>,
}

impl super::VbaInspector {
    fn program_form_at_mut(&mut self, window: &Window) -> Option<&mut ModalFormPrompt> {
        if let Some(id) = self.native_modeless_form(window) {
            return self.modeless_forms.get_mut(&id);
        }
        let inline = self.inline_modeless_form();
        self.debug_form.as_mut().or_else(|| self.modeless_forms.get_mut(&inline?))
    }
}

impl ModalFormPrompt {
    pub(super) fn is_native(&self) -> bool { self.native_window.is_some() }

    pub(super) fn new(
        instance: u64,
        model: RuntimeForm,
        response: Option<std::sync::mpsc::Sender<ModalFormAction>>,
        window: &mut Window,
        cx: &mut Context<BaseEditor>,
    ) -> Self {
        let focus = cx.focus_handle();
        if response.is_some() {
            focus.focus(window, cx);
        }
        let mut prompt = Self {
            instance,
            model,
            native_window: None,
            row_source_problem: None,
            inputs: Vec::new(),
            scrollbars: Vec::new(),
            subscriptions: Vec::new(),
            step_repeat: None,
            control_focus: Vec::new(),
            response: None,
            focus,
            pointer_capture: None,
            pending: VecDeque::new(),
            waiting_for_worker: false,
            enter_release_target: None,
        };
        prompt.sync_widgets(window, cx);
        prompt.response = response;
        prompt
    }

    pub(super) fn refresh(
        &mut self,
        model: RuntimeForm,
        response: Option<std::sync::mpsc::Sender<ModalFormAction>>,
        window: &mut Window,
        cx: &mut Context<BaseEditor>,
    ) {
        self.response = None;
        if model.name != self.model.name
            || model.controls.len() < self.model.controls.len()
            || model
                .controls
                .iter()
                .zip(&self.model.controls)
                .any(|(new, old)| new.kind != old.kind || new.name != old.name || new.parent != old.parent)
        {
            // A queued key or repeat tick must not target a replacement at the same index.
            self.step_repeat = None;
            self.pointer_capture = None;
            self.enter_release_target = None;
            self.pending.retain(|action| {
                matches!(action, ModalFormAction::Close | ModalFormAction::QueueOverflow)
            });
            self.inputs.clear();
            self.scrollbars.clear();
            self.subscriptions.clear();
            self.control_focus.clear();
        }
        self.model = model;
        self.sync_widgets(window, cx);
        self.waiting_for_worker = false;
        self.response = response;
        while let Some(mut action) = self.pending.pop_front() {
            if let ModalFormAction::TextKey(key) = &mut action {
                let Some(current) = self.text_key(key.code, window, cx) else { continue };
                *key = ModalTextKey { down: key.down, ..current };
            }
            self.respond(action);
            break;
        }
    }

    fn text_key(&self, code: i16, window: &mut Window, cx: &mut App) -> Option<ModalTextKey> {
        use gpui_kit::EntityInputHandler as _;

        let index = self.focused_control(window, cx)?;
        let control = &self.model.controls[index];
        if !control.kind.supports_text_key_press() || !self.model.control_enabled(index) || control.editing.locked {
            return None;
        }
        let input = self.inputs.get(index)?.as_ref()?.active(control.editing.multiline);
        let (previous, selection) = if let Some(state) = input.as_textarea() {
            state.update(cx, |state, cx| state.marked_text_range(window, cx).is_none()
                .then(|| (state.value().to_string(), state.selected_range())))?
        } else {
            input.as_input()?.update(cx, |state, cx| state.marked_text_range(window, cx).is_none()
                .then(|| (state.value().to_string(), state.selected_range())))?
        };
        Some(ModalTextKey { index, code, previous, selection, down: None })
    }

    fn update_row_sources(&mut self, workbook: &ibis_doc_model::Presentation) -> bool {
        let (changed, problem) = self.model.refresh_row_sources(workbook);
        let status_changed = self.row_source_problem != problem;
        self.row_source_problem = problem;
        status_changed || changed
    }

    fn sync_widgets(&mut self, window: &mut Window, cx: &mut Context<BaseEditor>) {
        append_control_widgets(
            &self.model,
            &mut self.inputs,
            &mut self.scrollbars,
            &mut self.subscriptions,
            window,
            cx,
        );
        let first_new_control = self.control_focus.len();
        for control in &self.model.controls[self.control_focus.len()..] {
            self.control_focus.push(
                (control.input_text().is_none() && control.kind.can_take_focus())
                    .then(|| cx.focus_handle()),
            );
        }
        for index in first_new_control..self.control_focus.len() {
            let handles = if let Some(input) = &self.inputs[index] {
                let mut handles = vec![input.single.focus_handle(cx)];
                if let Some(textarea) = &input.multiline {
                    handles.push(textarea.focus_handle(cx));
                }
                handles
            } else {
                self.control_focus[index].clone().into_iter().collect()
            };
            for handle in handles {
                let instance = self.instance;
                let focused = handle.clone();
                self.subscriptions.push(cx.on_focus_in(&handle, window, move |_, window, cx| {
                    let owner = cx.weak_entity();
                    let window = window.window_handle();
                    let focused = focused.clone();
                    cx.defer(move |cx| {
                        let _ = window.update(cx, |_, window, cx| {
                            if focused.is_focused(window) {
                                let _ = owner.update(cx, |editor, cx| {
                                    editor.inspected_program_form_focus(instance, index, window, cx);
                                });
                            }
                        });
                    });
                }));
            }
        }
        for (index, control) in self.model.controls.iter().enumerate() {
            if let Some(input) = &self.inputs[index] {
                input.update_mask(control.editing.password_char != 0, window, cx);
            }
            if self.pending.iter().any(|action| {
                matches!(action, ModalFormAction::FocusedControl {
                    index: pending, action: ControlAction::Text(_), ..
                } if *pending == index)
            }) {
                continue;
            }
            if let Some(input) = &self.inputs[index]
                && let Some(text) = control.input_text()
            {
                let state = input.active(control.editing.multiline);
                if let Some(area) = state.as_textarea() {
                    let value = normalized_lines(&text);
                    let wrap = control.editing.caption_wrap.unwrap_or(true);
                    let wrap_changed = input.wraps.replace(wrap) != wrap;
                    area.update(cx, |area, cx| {
                        if wrap_changed {
                            area.set_soft_wrap(wrap, window, cx);
                        }
                        if area.value().as_str() != value {
                            area.set_value(value, window, cx);
                        }
                    });
                } else if input.single.read(cx).value().as_str() != text.as_ref() {
                    input
                        .single
                        .update(cx, |state, cx| {
                            state.set_value(text.as_ref(), window, cx);
                            if let Some(range) = control.list.as_ref().and_then(|list| list.completion_selection()) {
                                state.set_selected_range(range, cx);
                            }
                        });
                }
            }
            if let (ControlKind::Numeric(settings), Some(slider)) =
                (control.kind, &self.scrollbars[index])
            {
                let value = settings.fraction(control.numeric_value());
                if slider.read(cx).value().start() != value {
                    slider.update(cx, |slider, cx| slider.set_value(value, window, cx));
                }
            }
        }
        if let Some((index, selection)) = self.model.take_requested_focus_with_selection() {
            if let Some(input) = self.inputs.get(index).and_then(Option::as_ref) {
                if let Some(mode) = selection {
                    let input = form_selection_input(&self.model, &self.inputs, index, mode);
                    apply_form_input_selection(input, mode, cx);
                }
                input
                    .active(self.model.controls[index].editing.multiline)
                    .focus_handle(cx)
                    .focus(window, cx);
            } else if let Some(focus) = self.control_focus.get(index).and_then(Option::as_ref) {
                focus.focus(window, cx);
            }
        }
    }

    fn control_focus_at(&self, index: usize, cx: &App) -> Option<FocusHandle> {
        if let Some(input) = self.inputs.get(index).and_then(Option::as_ref) {
            return Some(
                input
                    .active(self.model.controls[index].editing.multiline)
                    .focus_handle(cx),
            );
        }
        self.control_focus.get(index).and_then(Clone::clone)
    }

    fn focused_control(&self, window: &Window, cx: &App) -> Option<usize> {
        (0..self.model.controls.len()).find(|&index| {
            self.control_focus_at(index, cx)
                .is_some_and(|handle| handle.is_focused(window))
        })
    }

    fn action(
        &self,
        index: usize,
        action: ControlAction,
        window: &Window,
        cx: &App,
    ) -> ModalFormAction {
        ModalFormAction::FocusedControl {
            index,
            action,
            focus: self.focused_control(window, cx),
        }
    }

    fn respond(&mut self, action: ModalFormAction) {
        if let Some(response) = self.response.take() {
            self.waiting_for_worker = response.send(action).is_ok();
            return;
        }
        if !self.waiting_for_worker {
            return;
        }
        if let ModalFormAction::Pointer {
            moving: true,
            procedure,
            arguments,
        } = &action
            && let Some(ModalFormAction::Pointer {
                moving: true,
                procedure: previous,
                arguments: input,
            }) = self.pending.back()
            && procedure == previous
            && arguments.tab == input.tab
            && arguments.button == input.button
        {
            self.pending.pop_back();
        }
        if let ModalFormAction::PositionViewport { parent, axis, .. } = &action
            && let Some(ModalFormAction::PositionViewport {
                parent: previous_parent, axis: previous_axis, ..
            }) = self.pending.back()
            && parent == previous_parent && axis == previous_axis
        {
            self.pending.pop_back();
        }
        if self.pending.len() >= 256 {
            if !matches!(action, ModalFormAction::Pointer { moving: true, .. } | ModalFormAction::PositionViewport { .. }) {
                self.pending.clear();
                self.pending.push_back(ModalFormAction::QueueOverflow);
            }
            return;
        }
        self.pending.push_back(action);
    }

    fn pointer_action(
        &mut self,
        phase: PointerPhase,
        input: PointerInput,
        hovered: Option<PointerTarget>,
    ) -> Option<ModalFormAction> {
        if matches!(phase, PointerPhase::Up(1)) {
            self.step_repeat = None;
        }
        let (target, suffix, button) = route_pointer(&mut self.pointer_capture, hovered, phase)?;
        let procedure = pointer_procedure(&self.model, target, suffix)?;
        if !self
            .model
            .visibility
            .pointer_procedures
            .contains(&procedure.to_ascii_lowercase())
        {
            return None;
        }
        Some(ModalFormAction::Pointer {
            procedure,
            arguments: pointer_arguments(target, button, input),
            moving: matches!(phase, PointerPhase::Move),
        })
    }

    fn body(
        &self,
        modeless: Option<(u64, &std::collections::BTreeMap<u64, Self>)>,
        cx: &mut Context<BaseEditor>,
    ) -> Div {
        let view = FormView {
            instance: Some(self.instance),
            model: &self.model,
            inputs: &self.inputs,
            scrollbars: &self.scrollbars,
            control_focus: &self.control_focus,
        };
        let pointer = Rc::new(PointerLayout::default());
        let surface = pointer_surface(
            view.model,
            &pointer,
            BaseEditor::inspected_program_form_pointer,
            cx,
        );
        let choices = modeless
            .filter(|(_, forms)| forms.len() > 1)
            .map(|(current, forms)| {
                let buttons = forms
                    .iter()
                    .filter(|(_, form)| form.native_window.is_none())
                    .map(|(&id, form)| {
                        let label = form.model.caption.clone();
                        let button =
                            action_button(SharedString::from(format!("vba-modeless-{id}")))
                                .label(label)
                                .on_click(cx.listener(move |editor, _, _, cx| {
                                    if let Some(panel) =
                                        editor.wb_mut().panels.vba_inspector.as_mut()
                                    {
                                        panel.active_modeless_form = Some(id);
                                        cx.notify();
                                    }
                                }));
                        if current == id {
                            button.primary()
                        } else {
                            button
                        }
                    })
                    .collect::<Vec<_>>();
                h_flex().gap_2().children(buttons)
            });
        v_flex()
            .children(choices)
            .children(self.row_source_problem.as_ref().map(|problem| {
                div().px_2().py_1().child(problem.clone())
            }))
            .track_focus(&self.focus)
            .capture_key_down(cx.listener(|editor, event: &KeyDownEvent, window, cx| {
                if editor.program_form_key_down(&event.keystroke, window, cx) {
                    window.prevent_default();
                    cx.stop_propagation();
                }
            }))
            .capture_key_up(cx.listener(BaseEditor::program_form_key_up))
            .child(render_controls(&view, None, surface, &pointer, cx))
    }


    pub(super) fn panel(
        &self,
        modeless: Option<(u64, &std::collections::BTreeMap<u64, Self>)>,
        cx: &mut Context<BaseEditor>,
    ) -> SidebarPanel {
        let body = self.body(modeless, cx);
        let panel = SidebarPanel::with_footer(
            self.model.caption.clone(),
            body.into_any_element(),
            action_bar().action(
                ActionDefinition::new("vba-close-program-form", "", ActionButtonKind::Normal)
                    .label(text("_shell.close"))
                    .no_submit()
                    .on_click(cx.listener(|editor, _, window, cx| {
                        editor.close_inspected_vba_form(window, cx);
                    })),
            ),
        )
        .submit_type(SubmitType::None);
        if modeless.is_some() {
            panel.modeless_named("vba_program_modeless_userform")
        } else {
            panel.modal_named("vba_program_userform")
        }
    }
}

pub(crate) struct FormControlEvents {
    pub(crate) changed: Vec<usize>,
    pub(crate) control: String,
    pub(crate) action: Option<&'static str>,
    pub(crate) index: Option<ibis_vba::Value>,
}

pub(crate) fn apply_control_action(
    model: &mut RuntimeForm,
    index: usize,
    action: ControlAction,
    scroll_drag: &mut Option<(usize, i32)>,
    combo_edit: &Option<(usize, String)>,
) -> Result<Option<FormControlEvents>, ibis_vba::HostError> {
    if index >= model.controls.len() || !model.control_enabled(index) {
        return Ok(None);
    }
    let control = &mut model.controls[index];
    if control.editing.locked && control.kind.toggles() && matches!(action, ControlAction::Click) {
        return Ok(None);
    }
    if control.editing.locked && matches!(action,
        ControlAction::Text(_) | ControlAction::SelectListRow(..) | ControlAction::SelectFocusedListRow(_)
        | ControlAction::SearchList(_) | ControlAction::MoveListFocus { .. } | ControlAction::Step { .. }
        | ControlAction::Scroll(_) | ControlAction::ScrollBoundary { .. })
    {
        return Ok(None);
    }
        let action = if let ControlAction::SelectFocusedListRow(gesture) = action {
            let Some(list) = control.list.as_ref().filter(|list| list.is_multi_select()) else {
                return Ok(None);
            };
            ControlAction::SelectListRow(list.selected.unwrap_or(0), gesture)
        } else {
            action
        };
        let name = control.name.clone();
        let mut click_index = None;
    let mut auto_tab = false;
        let (changed, action_event) = match action {
            ControlAction::Text(mut value) if control.kind.has_text_value() => {
                control.editing.limit_user_input(&mut value);
                let changed = control.value != value;
                auto_tab = control.editing.reaches_input_limit(&control.value, &value);
                control.value = value;
                (if changed { vec![index] } else { Vec::new() }, None)
            }
            ControlAction::Text(mut value)
                if matches!(control.kind, ControlKind::ComboBox { editable: true }) =>
            {
                let Some(list) = &mut control.list else {
                    return Ok(None);
                };
                control.editing.limit_user_input(&mut value);
                let reached = control.editing.reaches_input_limit(&list.text(), &value);
                let (changed, confirmed) = list.enter_user_text(value)?;
                auto_tab = reached && (!control.editing.match_required || list.has_matching_text());
                (if changed { vec![index] } else { Vec::new() }, confirmed.then_some("Click"))
            }
            ControlAction::Text(_) => return Ok(None),
            ControlAction::CancelEdit => {
                let (Some((_, initial)), Some(list)) = (combo_edit, &mut control.list) else {
                    return Ok(None);
                };
                let changed = list
                    .enter_text(initial.clone())
                    ?;
                (if changed { vec![index] } else { Vec::new() }, None)
            }
            ControlAction::SelectListRow(row, gesture) => {
                let Some(list) = &mut control.list else {
                    return Ok(None);
                };
                if row >= list.items.len() {
                    return Ok(None);
                }
                let changed = list.choose_row(row, gesture);
                (
                    if changed { vec![index] } else { Vec::new() },
                    Some("Click"),
                )
            }
            ControlAction::SearchList(character) => {
                let Some(list) = &mut control.list else { return Ok(None) };
                let (changed, confirmed) = list.search_key(character, std::time::Instant::now());
                (if changed { vec![index] } else { Vec::new() }, confirmed.then_some("Click"))
            }
            ControlAction::MoveListFocus { forward, boundary, gesture } => {
                let changed = control
                    .list
                    .as_mut()
                    .is_some_and(|list| list.move_row_focus(forward, boundary, gesture));
                let click = changed && control.list.as_ref().is_some_and(|list| !list.is_multi_select());
                (if changed { vec![index] } else { Vec::new() }, click.then_some("Click"))
            }
            ControlAction::SelectFocusedListRow(_) | ControlAction::NavigateTabs { .. } | ControlAction::NavigateOption { .. } => {
                unreachable!("selection shortcut was resolved")
            }
            ControlAction::SelectTab { row, .. } => {
                let Some(tabs) = &mut control.tabs else {
                    return Ok(None);
                };
                if tabs.style == 2
                    || tabs.selected == row as i32
                    || tabs
                        .items
                        .get(row)
                        .is_none_or(|tab| !tab.enabled || !tab.visible)
                {
                    return Ok(None);
                }
                model.visibility.select_tab(index, tabs, row as i32);
                click_index = Some(ibis_vba::Value::Long(row as i32));
                (vec![index], Some("Click"))
            }
            ControlAction::ScrollBoundary { end } => {
                let ControlKind::Numeric(settings) = control.kind else { return Ok(None) };
                let next = if end { settings.max } else { settings.min };
                if settings.large_change.is_none() || next == control.numeric_value() {
                    return Ok(None);
                }
                control.value = next.to_string();
                (vec![index], None)
            }
            ControlAction::Scroll(fraction) => {
                let ControlKind::Numeric(settings) = control.kind else {
                    return Ok(None);
                };
                if settings.large_change.is_none() || !fraction.is_finite() {
                    return Ok(None);
                }
                let next = settings.position(fraction);
                if next == control.numeric_value() {
                    return Ok(None);
                }
                scroll_drag.get_or_insert((index, control.numeric_value()));
                control.value = next.to_string();
                (Vec::new(), Some("Scroll"))
            }
            ControlAction::ReleaseScroll => {
                let Some((dragged, initial)) = scroll_drag.take() else {
                    return Ok(None);
                };
                if dragged != index || control.numeric_value() == initial {
                    return Ok(None);
                }
                (vec![index], None)
            }
            ControlAction::Step { forward, page } => {
                let ControlKind::Numeric(settings) = control.kind else {
                    return Ok(None);
                };
                let amount = if page {
                    settings.large_change.unwrap_or(settings.small_change)
                } else {
                    settings.small_change
                };
                let current = control.numeric_value();
                let next = settings.offset(current, amount, forward);
                if next == current {
                    return Ok(None);
                }
                control.value = next.to_string();
                let event = if settings.large_change.is_none() {
                    Some(if forward { "SpinUp" } else { "SpinDown" })
                } else {
                    None
                };
                (vec![index], event)
            }
            ControlAction::Click if control.kind == ControlKind::OptionButton => {
                if control.selected() == Some(true) {
                    return Ok(None);
                }
                (model.select_control(index, Some(true)), Some("Click"))
            }
            ControlAction::Click if control.kind.toggles() => {
                let selected = control.toggle_click_value();
                (
                    model.select_control(index, selected),
                    selected.map(|_| "Click"),
                )
            }
            ControlAction::Click | ControlAction::Accelerator { .. } => (Vec::new(), Some("Click")),
        };
    if auto_tab {
        model.schedule_auto_tab(index);
    }
    Ok(Some(FormControlEvents { changed, control: name, action: action_event, index: click_index }))
}

impl super::VbaInspector {
    pub(super) fn inline_modeless_form(&self) -> Option<u64> {
        self.active_modeless_form.filter(|id| {
            self.modeless_forms.get(id).is_some_and(|form| form.native_window.is_none())
        }).or_else(|| {
            self.modeless_forms.iter().rev()
                .find_map(|(&id, form)| form.native_window.is_none().then_some(id))
        })
    }

    fn native_modeless_form(&self, window: &Window) -> Option<u64> {
        let target = window.window_handle();
        self.modeless_forms.iter().find_map(|(&id, form)| {
            (form.native_window == Some(target)).then_some(id)
        })
    }

    fn modeless_form_at(&self, window: &Window) -> Option<u64> {
        self.native_modeless_form(window).or_else(|| self.inline_modeless_form())
    }

    fn modeless_input_form(&self, window: &Window) -> Option<&ModalFormPrompt> {
        let instance = self.native_modeless_form(window).or_else(|| {
            self.debug_form.is_none().then(|| self.inline_modeless_form()).flatten()
        })?;
        self.modeless_forms.get(&instance)
    }
}

struct ModelessFormWindow {
    _tab_keys: Subscription,
    editor: WeakEntity<BaseEditor>,
    instance: u64,
    ready: Rc<Cell<bool>>,
}

impl Render for ModelessFormWindow {
    fn render(&mut self, window: &mut Window, cx: &mut Context<Self>) -> impl IntoElement {
        let instance = self.instance;
        let view = self.ready.get().then(|| self.editor.update(cx, |editor, cx| {
            let panel = editor.wb().panels.vba_inspector.as_ref()?;
            panel.loaded.as_ref()?;
            let form = panel.modeless_forms.get(&instance)?;
            if form.native_window != Some(window.window_handle()) {
                return None;
            }
            Some(form.body(None, cx).into_any_element())
        }).ok().flatten()).flatten();
        if view.is_none() && self.ready.get() {
            window.remove_window();
        }
        v_flex()
            .size_full()
            .overflow_hidden()
            .bg(cx.theme().background)
            .text_color(cx.theme().foreground)
            .children(view)
    }
}

#[ibis_office_macros::editor_ext(LiveFormExt)]
impl BaseEditor {
    pub(crate) fn sync_modeless_control_sources(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        if !self.wb().panels.vba_inspector.as_ref().is_some_and(|panel| {
            !panel.modeless_forms.is_empty()
        }) {
            return;
        }
        let workbook = self.document.presentation().clone();
        let current = window.window_handle();
        let owner = cx.weak_entity();
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        for (&id, prompt) in &mut panel.modeless_forms {
            let row_source_changed = prompt.update_row_sources(&workbook);
            let changes = prompt.model.control_source_changes(&workbook);
            if changes.is_empty() && !row_source_changed {
                continue;
            }
            for (index, value) in changes {
                prompt.model.controls[index].editing.refedit_baseline = None;
                prompt.model.controls[index].value = value;
            }
            if let Some(handle) = prompt.native_window.filter(|&handle| handle != current) {
                let owner = owner.clone();
                cx.defer(move |cx| {
                    let _ = handle.update(cx, |_, native, cx| {
                        let _ = owner.update(cx, |editor, cx| {
                            if let Some(prompt) = editor.wb_mut().panels.vba_inspector.as_mut()
                                .and_then(|panel| panel.modeless_forms.get_mut(&id))
                                .filter(|prompt| prompt.native_window == Some(handle))
                            {
                                prompt.sync_widgets(native, cx);
                                cx.notify();
                            }
                        });
                    });
                });
            } else {
                prompt.sync_widgets(window, cx);
                cx.notify();
            }
        }
    }

    pub(crate) fn refresh_modeless_vba_forms(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let Some(panel) = self.wb().panels.vba_inspector.as_ref() else { return };
        let snapshots = panel.loaded.as_ref().map_or_else(Vec::new, |(_, runner, _)| runner.modeless_forms());
        let snapshots = snapshots.into_iter().map(|(id, mut form)| {
            let workbook = self.document.presentation();
            form.refresh_control_sources(workbook);
            let (_, problem) = form.refresh_row_sources(workbook);
            (id, form, problem)
        }).collect::<Vec<_>>();
        let owner = cx.weak_entity();
        let current = window.window_handle();
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else { return };
        panel.modeless_forms.retain(|id, form| {
            if snapshots.iter().any(|(current, _, _)| id == current) {
                return true;
            }
            if let Some(handle) = form.native_window {
                cx.defer(move |cx| {
                    let _ = handle.update(cx, |_, window, _| window.remove_window());
                });
            }
            false
        });
        for (id, model, problem) in snapshots {
            // VBA can hide or unload a modeless form before the UI gets control.
            if model.visibility.activation_pending && (cfg!(target_family = "wasm") || panel.modeless_forms.contains_key(&id)) {
                let editor = owner.clone();
                window.defer(cx, move |window, cx| {
                    let _ = editor.update(cx, |editor, cx| {
                        editor.modeless_vba_form_action(id, ModalFormAction::Presented, window, cx);
                    });
                });
            }
            if let Some(form) = panel.modeless_forms.get_mut(&id) {
                if let Some(handle) = form.native_window.filter(|handle| *handle != current) {
                    let owner = owner.clone();
                    cx.defer(move |cx| {
                        let _ = handle.update(cx, |_, native, cx| {
                            let _ = owner.update(cx, |editor, cx| {
                                let Some(form) = editor.wb_mut().panels.vba_inspector.as_mut()
                                    .and_then(|panel| panel.modeless_forms.get_mut(&id))
                                    .filter(|form| form.native_window == Some(handle))
                                else { return };
                                native.set_window_title(&model.caption);
                                form.row_source_problem = problem;
                                form.refresh(model, None, native, cx);
                                cx.notify();
                            });
                        });
                    });
                } else {
                    if form.native_window.is_some() {
                        window.set_window_title(&model.caption);
                    }
                    form.row_source_problem = problem;
                    form.refresh(model, None, window, cx);
                }
            } else {
                let mut prompt = ModalFormPrompt::new(id, model, None, window, cx);
                prompt.row_source_problem = problem;
                panel.modeless_forms.insert(id, prompt);
                panel.active_modeless_form = Some(id);
                if !cfg!(target_family = "wasm") {
                    let owner = owner.clone();
                    cx.defer(move |cx| {
                        let _ = owner.update(cx, |editor, cx| editor.open_native_modeless_form(id, cx));
                    });
                }
            }
        }
        panel.active_modeless_form = panel.inline_modeless_form();
    }

    fn open_native_modeless_form(&mut self, instance: u64, cx: &mut Context<Self>) {
        let Some(model) = self.wb().panels.vba_inspector.as_ref()
            .and_then(|panel| panel.modeless_forms.get(&instance))
            .filter(|form| form.native_window.is_none())
            .map(|form| form.model.clone())
        else { return };
        let owner = cx.weak_entity();
        let observer = owner.clone();
        let ready = Rc::new(Cell::new(false));
        let view_ready = ready.clone();
        let size = size(points(model.width).max(px(100.)), points(model.height).max(px(50.)));
        let options = WindowOptions {
            window_bounds: Some(WindowBounds::Windowed(Bounds::centered(None, size, cx))),
            titlebar: Some(TitlebarOptions {
                title: Some(model.caption.clone().into()),
                ..Default::default()
            }),
            ..Default::default()
        };
        let opened = cx.open_window(options, move |window, cx| {
            let close = observer.clone();
            window.on_window_should_close(cx, move |window, cx| {
                close.update(cx, |editor, cx| {
                    editor.modeless_vba_form_action(instance, ModalFormAction::Close, window, cx);
                }).is_err()
            });
            let form = cx.new(|cx| {
                if let Some(owner) = observer.upgrade() {
                    cx.observe(&owner, |_, _, cx| cx.notify()).detach();
                    cx.observe_release_in(&owner, window, |_, _, window, _| window.remove_window()).detach();
                }
                cx.observe_window_activation(window, |view: &mut ModelessFormWindow, window, cx| {
                    if !view.ready.get() || !window.is_window_active() {
                        return;
                    }
                    let id = view.instance;
                    let _ = view.editor.update(cx, |editor, cx| {
                        if editor.wb().panels.vba_inspector.as_ref()
                            .and_then(|panel| panel.native_modeless_form(window)) == Some(id)
                        {
                            editor.modeless_vba_form_action(id, ModalFormAction::WindowActivated, window, cx);
                        }
                    });
                }).detach();
                // The input widget consumes Tab as a bound action before
                // low-level capture_key_down. Route it through VBA first.
                let handle = window.window_handle();
                let target = observer.clone();
                let tab_keys = cx.intercept_keystrokes(move |event, window, cx| {
                    let key = &event.keystroke;
                    if window.window_handle() != handle || key.key != "tab"
                        || key.modifiers.alt || key.modifiers.control || key.modifiers.platform
                    {
                        return;
                    }
                    if target.update(cx, |editor, cx| {
                        let live = editor.wb().panels.vba_inspector.as_ref()
                            .and_then(|panel| panel.native_modeless_form(window)) == Some(instance);
                        live && editor.program_form_key_down(key, window, cx)
                    }).unwrap_or(false) {
                        window.prevent_default();
                        cx.stop_propagation();
                    }
                });
                ModelessFormWindow { editor: observer, instance, ready: view_ready, _tab_keys: tab_keys }
            });
            cx.new(|cx| Root::new(form, window, cx))
        });
        let Ok(handle) = opened else { return };
        let handle: AnyWindowHandle = handle.into();
        if let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut()
            && let Some(form) = panel.modeless_forms.get_mut(&instance)
        {
            form.native_window = Some(handle);
            panel.active_modeless_form = panel.inline_modeless_form();
        }
        // Recreate input entities and subscriptions against their actual window.
        cx.defer(move |cx| {
            let _ = handle.update(cx, |_, window, cx| {
                let result = owner.update(cx, |editor, cx| {
                    let Some(form) = editor.wb_mut().panels.vba_inspector.as_mut()
                        .and_then(|panel| panel.modeless_forms.get_mut(&instance))
                        .filter(|form| form.native_window == Some(handle))
                    else {
                        window.remove_window();
                        return;
                    };
                    let mut actual = ModalFormPrompt::new(instance, form.model.clone(), None, window, cx);
                    actual.native_window = Some(handle);
                    actual.focus.focus(window, cx);
                    *form = actual;
                    ready.set(true);
                    if form.model.visibility.activation_pending {
                        editor.modeless_vba_form_action(instance, ModalFormAction::Presented, window, cx);
                    }
                    cx.notify();
                });
                if result.is_err() {
                    window.remove_window();
                }
            });
        });
        cx.notify();
    }

    fn modeless_vba_form_action(
        &mut self, instance: u64, action: ModalFormAction, window: &mut Window, cx: &mut Context<Self>,
    ) {
        if self.is_read_only() {
            return;
        }
        let selection = self.vba_current_selection();
        let worksheet = self.current_slide;
        let Some(mut cached) = self.wb_mut().panels.vba_inspector.as_mut().and_then(|panel| panel.loaded.take()) else {
            return;
        };
        let runner = &mut cached.1;
        let mut events = self.wb_mut().panels.vba_events.take();
        let standalone = WorkbookEventRuntime::for_runner(runner);
        runner.allow_modeless_forms(true);
        runner.set_selection(selection.clone());
        let execution = WorkbookExecution::ProjectFormAction { runner, instance, action };
        let output = match &mut events {
            Some(events) => {
                events.runtime.set_selection(selection);
                events.runtime.dispatch(&mut self.document, worksheet, execution,
                    &mut events.sheets, events.workbook.as_mut(), &mut events.enabled)
            }
            None => {
                let mut runtime = standalone;
                runtime.dispatch(&mut self.document, worksheet, execution, &mut Default::default(), None, &mut true)
            }
        };
        runner.allow_modeless_forms(false);
        self.apply_vba_selection(events.as_ref().map_or_else(|| runner.selection(), |events| events.runtime.selection()));
        self.wb_mut().panels.vba_events = events;
        if let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() {
            let message = match output {
                Ok(evaluation) => evaluation.immediate_output.join("\n"),
                Err(error) => error.to_string(),
            };
            if !message.is_empty() {
                panel.output.update(cx, |output, cx| output.set_value(message, window, cx));
            }
            panel.loaded = Some(cached);
        }
        self.refresh_modeless_vba_forms(window, cx);
        self.sync_shape_formulas(cx);
        self.sync_peers(cx);
        cx.notify();
    }

    pub(crate) fn show_inspected_vba_form(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        if self.is_read_only() {
            return;
        }
        let worksheet = self.current_slide;
        let selection = self.vba_current_selection();
        let workbook_events_enabled = self
            .wb()
            .panels
            .vba_events
            .as_ref()
            .is_none_or(|events| events.enabled);
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        panel.store_draft(cx);
        let selected_form = panel.modules[panel.selected].name.to_lowercase();
        if let Some(live) = panel.hidden_forms.remove(&selected_form) {
            live.runner.set_selection(selection.clone());
            if let Some(events) = &self.wb().panels.vba_events {
                events.runtime.set_selection(selection);
            }
            self.display_inspected_form(live, false, window, cx);
            return;
        }
        let Some(panel) = self.wb().panels.vba_inspector.as_ref() else {
            return;
        };
        let output = panel.output.clone();
        let module = &panel.modules[panel.selected];
        let design = match &module.design {
            Some(Ok(design)) => design,
            _ => return,
        };
        let model = design.instantiate_for_workbook(
            &module.name,
            module.form_objects.as_deref().unwrap_or_default(),
            self.document.presentation(),
            worksheet,
        );
        let runner = super::compile_workbook_module_with_references(
            &panel.modules,
            panel.selected,
            &panel.automation,
            panel.completions.reference_bindings(),
        );
        let (model, mut runner) = match (model, runner) {
            (Ok(model), Ok(runner)) => (model, runner),
            (Err(error), _) | (_, Err(error)) => {
                output.update(cx, |output, cx| output.set_value(error, window, cx));
                return;
            }
        };
        panel.event_runtime.bind(&mut runner);
        runner.set_selection(selection.clone());
        let live = LiveForm {
            model,
            runner,
            worksheet,
            inputs: Vec::new(),
            scrollbars: Vec::new(),
            step_repeat: None,
            scroll_drag: None,
            _subscriptions: Vec::new(),
            message: String::new(),
            combo_edit: None,
            workbook_events_enabled,
            pointer_capture: None,
            control_focus: Vec::new(),
            command_release: None,
        };
        if let Some(events) = &self.wb().panels.vba_events {
            events.runtime.set_selection(selection);
        }
        self.display_inspected_form(live, true, window, cx);
    }

    fn display_inspected_form(
        &mut self,
        mut live: LiveForm,
        initialize: bool,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let mut events = self.wb_mut().panels.vba_events.take();
        let shown = if initialize {
            live.show(&mut self.document, &mut events)
        } else {
            live.activate(&mut self.document, &mut events)
        };
        self.apply_vba_selection(events.as_ref().map_or_else(
            || live.runner.selection(),
            |events| events.runtime.selection(),
        ));
        self.wb_mut().panels.vba_events = events;
        let close = match shown {
            Ok(close) => close,
            Err(error) => {
                live.message = error;
                true
            }
        };
        self.return_form(live, close, window, cx);
    }

    fn inspected_vba_active_text_mode(&self, index: usize, multiline: bool, window: &Window) -> bool {
        self.wb()
            .panels
            .vba_inspector
            .as_ref()
            .and_then(|panel| {
                if let Some(id) = panel.native_modeless_form(window) {
                    return panel.modeless_forms.get(&id).map(|form| &form.model);
                }
                panel.debug_form.as_ref().map(|form| &form.model)
                    .or_else(|| panel.live.as_ref().map(|form| &form.model))
                    .or_else(|| panel.inline_modeless_form().and_then(|id| panel.modeless_forms.get(&id)).map(|form| &form.model))
            })
            .and_then(|model| model.controls.get(index))
            .is_some_and(|control| control.editing.multiline == multiline)
    }

    pub(crate) fn inspected_vba_form_command_key(
        &mut self,
        key: &Keystroke,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) -> bool {
        use gpui_kit::EntityInputHandler as _;
        use gpui_kit::component::global_state::GlobalState;

        if self.dialog.key != Some("vba_userform")
            || self.sheet_range_pick_active()
            || (!key.modifiers.alt && !matches!(key.key.as_str(), "enter" | "escape" | "tab"))
            || key.modifiers.control
            || key.modifiers.platform
            || (key.modifiers.shift && !key.modifiers.alt && key.key != "tab")
            || GlobalState::is_in_deferred_context(cx)
        {
            return false;
        }
        let Some(form) = self
            .wb()
            .panels
            .vba_inspector
            .as_ref()
            .and_then(|panel| panel.live.as_ref())
        else {
            return false;
        };
        let focused = form.focused_control(window, cx);
        let focused_input = focused.and_then(|index| {
            Some(
                form.inputs
                    .get(index)?
                    .as_ref()?
                    .active(form.model.controls[index].editing.multiline),
            )
        });
        if focused_input.as_ref().is_some_and(|input| {
            if let Some(input) = input.as_input() {
                input.update(cx, |state, cx| {
                    state.marked_text_range(window, cx).is_some()
                })
            } else if let Some(input) = input.as_textarea() {
                input.update(cx, |state, cx| {
                    state.marked_text_range(window, cx).is_some()
                })
            } else {
                false
            }
        }) {
            return false;
        }
        if key.modifiers.alt {
            let Some((index, action)) = form_accelerator_action(&form.model, key) else {
                return false;
            };
            self.inspected_vba_form_action(index, action, window, cx);
            window.prevent_default();
            return true;
        }
        if let Some(index) = focused {
            let control = &form.model.controls[index];
            if control.editing.multiline {
                if key.key == "enter" && control.editing.enter_key_behavior {
                    return false;
                }
                if form_text_wants_tab(&control.editing, key)
                    && let Some(input) = focused_input.as_ref()
                {
                    let editable = !control.editing.locked && form.model.control_enabled(index);
                    let action = self.inspected_vba_form_key(index, key, false, window, cx);
                    if editable && action == KeyAction::Continue {
                        replace_form_input(input, '\t', window, cx);
                    }
                    if let Some(form) = self
                        .wb_mut()
                        .panels
                        .vba_inspector
                        .as_mut()
                        .and_then(|panel| panel.live.as_mut())
                    {
                        form.command_release = Some((9, Some(index)));
                    }
                    window.prevent_default();
                    return true;
                }
            }
        }
        let enter_moves = key.key == "enter"
            && focused.is_some_and(|index| form.model.controls[index].kind == ControlKind::TextBox)
            && form.command_for_key("enter", focused).is_none();
        if key.key == "tab" || enter_moves {
            if form.tab_target(focused, key.modifiers.shift).is_none() {
                return false;
            }
            let move_focus = focused.is_none_or(|index| {
                self.inspected_vba_form_key(index, key, false, window, cx) == KeyAction::Continue
            });
            if let Some(form) = self
                .wb_mut()
                .panels
                .vba_inspector
                .as_mut()
                .and_then(|panel| panel.live.as_mut())
            {
                form.command_release = Some((if enter_moves { 13 } else { 9 }, focused));
                if move_focus
                    && let Some(target) = form.tab_target(focused, key.modifiers.shift)
                    && let Some(handle) = form.control_focus_at(target, cx)
                {
                    if Some(target) != focused {
                        let selection = form_selection_input(&form.model, &form.inputs, target, FormFocusSelection::Tab);
                        apply_form_input_selection(selection, FormFocusSelection::Tab, cx);
                    }
                    handle.focus(window, cx);
                }
            }
            window.prevent_default();
            return true;
        }
        let Some(index) = form.command_for_key(key.key.as_str(), focused) else {
            return false;
        };
        self.inspected_vba_form_action(index, ControlAction::Click, window, cx);
        if let Some(form) = self
            .wb_mut()
            .panels
            .vba_inspector
            .as_mut()
            .and_then(|panel| panel.live.as_mut())
        {
            let enter = key.key == "enter";
            form.command_release = Some((if enter { 13 } else { 27 }, enter.then_some(index)));
        }
        window.prevent_default();
        true
    }

    fn inspected_vba_form_command_key_up(
        &mut self,
        event: &KeyUpEvent,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let Some(form) = self
            .wb_mut()
            .panels
            .vba_inspector
            .as_mut()
            .and_then(|panel| panel.live.as_mut())
        else {
            return;
        };
        if let Some((code, target)) = form.command_release
            && Some(code) == forms_key_code(&event.keystroke.key)
        {
            form.command_release = None;
            if let Some(index) = target {
                self.inspected_vba_form_key(index, &event.keystroke, true, window, cx);
            }
            cx.stop_propagation();
        }
    }

    fn inspected_vba_form_input_focus(
        &mut self,
        index: usize,
        focused: bool,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        if self.wb().panels.vba_inspector.as_ref()
            .is_some_and(|panel| panel.native_modeless_form(window).is_some())
        {
            return;
        }
        if !focused && self.toolbar_search_open == Some("vba-form-combo") {
            // The popup belongs to the combo and can resolve the incomplete edit.
            return;
        }
        let Some(form) = self
            .wb_mut()
            .panels
            .vba_inspector
            .as_mut()
            .and_then(|panel| panel.live.as_mut())
        else {
            return;
        };
        let validated = if focused {
            form.focus_input(index)
        } else if form
            .combo_edit
            .as_ref()
            .is_some_and(|(edited, _)| *edited == index)
        {
            form.finish_combo_edit(None)
        } else {
            return;
        };
        if let Err(blocked) = validated {
            form.message = text("xlsx.vba-form-match-required").to_string();
            refocus_combo_input(form, blocked, window, cx);
            cx.notify();
        }
    }

    fn inspected_program_form_focus(
        &mut self, instance: u64, index: usize, window: &mut Window, cx: &mut Context<Self>,
    ) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else { return };
        if panel.native_modeless_form(window).is_none()
            && let Some(prompt) = panel.debug_form.as_mut()
            && prompt.instance == instance
        {
            prompt.respond(ModalFormAction::Focus(index));
        } else if panel.modeless_form_at(window) == Some(instance) {
            self.modeless_vba_form_action(instance, ModalFormAction::Focus(index), window, cx);
        }
    }

    fn inspected_program_form_pointer(
        &mut self, phase: PointerPhase, input: PointerInput, hovered: Option<PointerTarget>,
        window: &mut Window, cx: &mut Context<Self>,
    ) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else { return };
        if panel.native_modeless_form(window).is_none()
            && let Some(form) = panel.debug_form.as_mut()
        {
            if let Some(action) = form.pointer_action(phase, input, hovered) {
                form.respond(action);
                cx.notify();
            }
            return;
        }
        if let Some(id) = panel.modeless_form_at(window)
            && let Some(form) = panel.modeless_forms.get_mut(&id)
            && let Some(action) = form.pointer_action(phase, input, hovered)
        {
            self.modeless_vba_form_action(id, action, window, cx);
        }
    }

    fn scroll_inspected_form_viewport(
        &mut self,
        parent: Option<usize>,
        delta: [f64; 2],
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let actions = delta.map(|motion| if motion < 0. { 1 } else if motion > 0. { 2 } else { 0 });
        self.inspected_viewport_action(ModalFormAction::ScrollViewport { parent, actions, delta }, window, cx);
    }

    fn inspected_viewport_action(
        &mut self,
        action: ModalFormAction,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else { return };
        if let Some(id) = panel.native_modeless_form(window) {
            self.modeless_vba_form_action(id, action, window, cx);
        } else if let Some(form) = panel.debug_form.as_mut() {
            form.respond(action);
            cx.notify();
        } else if let Some(mut form) = panel.live.take() {
            let selection = self.vba_current_selection();
            form.runner.set_selection(selection.clone());
            let mut events = self.wb_mut().panels.vba_events.take();
            let mut standalone = WorkbookEventRuntime::for_runner(&form.runner);
            let execution = WorkbookExecution::PreviewViewport {
                runner: &mut form.runner, form: &mut form.model, action,
            };
            let result = if let Some(events) = &mut events {
                events.runtime.set_selection(selection);
                events.runtime.dispatch(
                    &mut self.document, form.worksheet, execution,
                    &mut events.sheets, events.workbook.as_mut(), &mut events.enabled,
                )
            } else {
                standalone.dispatch(
                    &mut self.document, form.worksheet, execution,
                    &mut Default::default(), None, &mut form.workbook_events_enabled,
                )
            };
            match result {
                Ok(result) if !result.immediate_output.is_empty() =>
                    form.message = result.immediate_output.join("\n"),
                Err(error) => form.message = error.to_string(),
                _ => {}
            }
            let close = if form.model.close_requested {
                match form.close(&mut self.document, 1, &mut events) {
                    Ok(close) => close,
                    Err(error) => {
                        form.message = error;
                        false
                    }
                }
            } else {
                false
            };
            self.apply_vba_selection(events.as_ref().map_or_else(
                || form.runner.selection(), |events| events.runtime.selection(),
            ));
            self.wb_mut().panels.vba_events = events;
            self.return_form(form, close, window, cx);
        } else if let Some(id) = panel.inline_modeless_form() {
            self.modeless_vba_form_action(id, action, window, cx);
        }
    }

    fn inspected_vba_form_pointer(
        &mut self,
        phase: PointerPhase,
        input: PointerInput,
        hovered: Option<PointerTarget>,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        let Some(form) = panel.live.as_mut() else {
            return;
        };
        if matches!(phase, PointerPhase::Up(1)) {
            form.step_repeat = None;
        }
        if matches!(phase, PointerPhase::Down(1))
            && let Some(index) = hovered.and_then(|target| target.control)
            && form.model.control_enabled(index)
            && matches!(form.model.controls[index].kind, ControlKind::Button(keys) if !keys.keep_focus_on_click)
            && let Some(focus) = form.control_focus_at(index, cx)
        {
            focus.focus(window, cx);
        }
        let Some((target, suffix, button)) = form.route_pointer(hovered, phase) else {
            return;
        };
        let Some(procedure) = form.pointer_procedure(target, suffix) else {
            return;
        };
        let Some(mut form) = panel.live.take() else {
            return;
        };
        form.sync_active_control(window, cx);

        let selection = self.vba_current_selection();
        form.runner.set_selection(selection.clone());
        let mut events = self.wb_mut().panels.vba_events.take();
        if let Some(events) = &events {
            events.runtime.set_selection(selection);
        }
        let close = match form.fire_pointer(
            &mut self.document,
            &procedure,
            target,
            button,
            input,
            &mut events,
        ) {
            Ok(close) => close,
            Err(error) => {
                form.message = error;
                false
            }
        };
        self.apply_vba_selection(events.as_ref().map_or_else(
            || form.runner.selection(),
            |events| events.runtime.selection(),
        ));
        self.wb_mut().panels.vba_events = events;
        self.return_form(form, close, window, cx);
    }

    fn inspected_vba_form_key(
        &mut self,
        index: usize,
        key: &Keystroke,
        released: bool,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) -> KeyAction {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return KeyAction::Continue;
        };
        if panel.native_modeless_form(window).is_some() {
            return KeyAction::Continue;
        }
        let Some(form) = panel.live.as_ref() else {
            return KeyAction::Continue;
        };
        let Some(control) = form.model.controls.get(index) else {
            return KeyAction::Continue;
        };
        if !form.model.control_enabled(index) {
            return KeyAction::Continue;
        }
        let name = control.name.clone();
        let handlers = if released {
            &["KeyUp"][..]
        } else {
            &["KeyDown", "KeyPress"][..]
        };
        if !handlers
            .iter()
            .any(|event| form.runner.has_procedure(&format!("{name}_{event}")))
        {
            return KeyAction::Continue;
        }
        let mut form = panel.live.take().expect("checked live form");
        form.sync_active_control(window, cx);
        let selection = self.vba_current_selection();
        form.runner.set_selection(selection.clone());
        let mut events = self.wb_mut().panels.vba_events.take();
        if let Some(events) = &events {
            events.runtime.set_selection(selection);
        }
        let (action, close) =
            match form.fire_key(&mut self.document, &name, key, released, &mut events) {
                Ok(result) => result,
                Err(error) => {
                    form.message = error;
                    (KeyAction::Suppress, false)
                }
            };
        self.apply_vba_selection(events.as_ref().map_or_else(
            || form.runner.selection(),
            |events| events.runtime.selection(),
        ));
        self.wb_mut().panels.vba_events = events;
        self.return_form(form, close, window, cx);
        action
    }

    fn inspected_vba_step_delay(
        &mut self, instance: Option<u64>, index: usize, forward: bool, page: bool, window: &Window,
    ) -> Option<(i32, bool)> {
        let panel = self.wb_mut().panels.vba_inspector.as_mut()?;
        let (model, busy) = if let Some(id) = instance {
            let form = panel.program_form_at_mut(window).filter(|form| form.instance == id)?;
            (&form.model, form.waiting_for_worker)
        } else {
            (&panel.live.as_ref()?.model, false)
        };
        let control = model.controls.get(index)?;
        let ControlKind::Numeric(settings) = control.kind else {
            return None;
        };
        let current = control.numeric_value();
        let amount = if page {
            settings.large_change?
        } else {
            settings.small_change
        };
        (model.control_enabled(index) && !control.editing.locked && settings.offset(current, amount, forward) != current)
            .then_some((settings.delay, busy))
    }

    fn start_inspected_vba_step(
        &mut self,
        instance: Option<u64>,
        index: usize,
        forward: bool,
        page: bool,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let Some((delay, _)) = self.inspected_vba_step_delay(instance, index, forward, page, window) else {
            return;
        };
        self.inspected_vba_form_action(index, ControlAction::Step { forward, page }, window, cx);
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else { return };
        let repeat = if let Some(id) = instance {
            let Some(form) = panel.program_form_at_mut(window).filter(|form| form.instance == id) else {
                return;
            };
            &mut form.step_repeat
        } else {
            let Some(form) = panel.live.as_mut() else { return };
            &mut form.step_repeat
        };
        *repeat = Some(cx.spawn_in(window, async move |editor, cx| {
            let timer = cx.background_executor().clone();
            let mut interval = step_repeat_interval(delay, true);
            loop {
                timer.timer(interval).await;
                let next = editor.update_in(cx, |editor, window, cx| {
                    if !window.is_window_active() {
                        return None;
                    }
                    let (delay, busy) = editor.inspected_vba_step_delay(instance, index, forward, page, window)?;
                    // Do not accumulate timer ticks while a modal callback is paused in VBA.
                    if busy {
                        return Some(step_repeat_interval(delay, false));
                    }
                    editor.inspected_vba_form_action(
                        index,
                        ControlAction::Step { forward, page },
                        window,
                        cx,
                    );
                    Some(step_repeat_interval(delay, false))
                });
                let Ok(Some(next)) = next else { break };
                interval = next;
            }
        }));
    }

    fn program_form_key_down(
        &mut self, key: &Keystroke, window: &mut Window, cx: &mut Context<Self>,
    ) -> bool {
        self.modeless_form_cancels_key_down(key, window, cx)
            || self.program_form_command_key(key, window, cx)
            || self.program_selection_key(key, window, cx)
            || self.modeless_form_key_press(key, window, cx)
            || self.modal_form_key_press(key, window, cx)
    }

    fn program_form_command_key(
        &mut self, key: &Keystroke, window: &mut Window, cx: &mut Context<Self>,
    ) -> bool {
        use gpui_kit::EntityInputHandler as _;

        if key.modifiers.control || key.modifiers.platform
            || (!key.modifiers.alt && !matches!(key.key.as_str(), "tab" | "enter" | "escape"))
            || (key.modifiers.shift && !key.modifiers.alt && key.key != "tab")
        {
            return false;
        }
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut()
        else { return false };
        let is_modal = panel.debug_form.is_some() && panel.native_modeless_form(window).is_none();
        let Some(form) = panel.program_form_at_mut(window)
        else { return false };
        let focused = form.focused_control(window, cx);
        if let Some(index) = focused {
            let control = &form.model.controls[index];
            if let Some(input) = form.inputs.get(index).and_then(Option::as_ref) {
                let marked = if let Some(area) = input.active(control.editing.multiline).as_textarea() {
                    area.update(cx, |state, cx| state.marked_text_range(window, cx).is_some())
                } else {
                    input.single.update(cx, |state, cx| state.marked_text_range(window, cx).is_some())
                };
                if marked { return false; }
            }
            if control.editing.multiline && key.key == "enter" && control.editing.enter_key_behavior {
                return false;
            }
            if form_text_wants_tab(&control.editing, key)
                && let Some(input) = form.inputs.get(index).and_then(Option::as_ref)
            {
                if !control.editing.locked && form.model.control_enabled(index) {
                    let input = input.active(true);
                    replace_form_input(&input, '\t', window, cx);
                }
                return true;
            }
        }
        if key.modifiers.alt {
            let Some((index, action)) = form_accelerator_action(&form.model, key) else {
                return false;
            };
            if matches!(action, ControlAction::SelectTab { .. })
                && let Some(handle) = form.control_focus_at(index, cx)
            {
                handle.focus(window, cx);
            }
            self.inspected_vba_form_action(index, action, window, cx);
            return true;
        }
        if let Some(index) = form_command_button(&form.model, key.key.as_str(), focused) {
            if key.key == "enter" {
                form.enter_release_target = Some(index);
            }
            self.inspected_vba_form_action(index, ControlAction::Click, window, cx);
            return true;
        }
        if is_modal && key.key == "tab" {
            form.respond(ModalFormAction::TabKey { focused, shift: forms_shift_state(key.modifiers) });
            return true;
        }
        if key.key == "tab" || (key.key == "enter" && focused.is_some_and(|index| {
            form.model.controls[index].kind == ControlKind::TextBox
        })) {
            let backwards = key.modifiers.shift;
            let (target, can_leave) = form_tab_route(&form.model, focused, backwards);
            let local_handle = target.and_then(|index| form.control_focus_at(index, cx));
            let local_selection = target.filter(|&index| Some(index) != focused).and_then(|index| {
                form_selection_input(&form.model, &form.inputs, index, FormFocusSelection::Tab)
            });
            if key.key == "tab" && can_leave
                && self.focus_next_modeless_form(backwards, window, cx)
            {
                return true;
            }
            if let Some(handle) = local_handle {
                apply_form_input_selection(local_selection, FormFocusSelection::Tab, cx);
                handle.focus(window, cx);
                return true;
            }
        }
        // Prevent the surrounding dialog's cancel key from implicitly unloading a UserForm.
        key.key == "escape"
    }

    fn modeless_form_cancels_key_down(
        &mut self, key: &Keystroke, window: &mut Window, cx: &mut Context<Self>,
    ) -> bool {
        if key.modifiers.platform {
            return false;
        }
        let Some(code) = forms_key_code(&key.key) else { return false };
        let Some(form) = self.wb().panels.vba_inspector.as_ref()
            .and_then(|panel| panel.modeless_input_form(window))
        else { return false };
        let control = form.focused_control(window, cx);
        if (matches!(key.key.as_str(), "enter" | "escape")
                && form_command_button(&form.model, &key.key, control).is_some())
            || control.is_none() && form.model.controls.iter().enumerate().any(|(index, control)| {
                control.kind.can_take_focus() && form.model.control_enabled(index)
            })
        {
            return false;
        }
        if let Some(index) = control
            && let Some(input) = form.inputs.get(index).and_then(Option::as_ref)
        {
            use gpui_kit::EntityInputHandler as _;
            let input = input.active(form.model.controls[index].editing.multiline);
            let marked = if let Some(state) = input.as_textarea() {
                state.update(cx, |state, cx| state.marked_text_range(window, cx).is_some())
            } else if let Some(state) = input.as_input() {
                state.update(cx, |state, cx| state.marked_text_range(window, cx).is_some())
            } else {
                false
            };
            if marked {
                return false;
            }
        }
        let instance = form.instance;
        self.modeless_key_decision(instance, control, code, Some(forms_shift_state(key.modifiers)), window, cx) == 0
    }

    fn program_form_key_up(
        &mut self, event: &KeyUpEvent, window: &mut Window, cx: &mut Context<Self>,
    ) {
        if event.keystroke.modifiers.platform {
            return;
        }
        let Some(code) = forms_key_code(&event.keystroke.key) else { return };
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else { return };
        let is_modal = panel.debug_form.is_some() && panel.native_modeless_form(window).is_none();
        let Some(form) = panel.program_form_at_mut(window) else { return };
        let command_target = if code == 13 { form.enter_release_target.take() } else { None };
        let control = command_target.or_else(|| form.focused_control(window, cx));
        if code == 27 && form_command_button(&form.model, "escape", control).is_some() {
            return;
        }
        if control.is_none() && form.model.controls.iter().enumerate().any(|(index, control)| {
            control.kind.can_take_focus() && form.model.control_enabled(index)
        }) {
            return;
        }
        let instance = form.instance;
        let action = ModalFormAction::KeyUp {
            control, code, shift: forms_shift_state(event.keystroke.modifiers),
            after_tab_navigation: is_modal && code == 9,
        };
        if is_modal && let Some(form) = &mut panel.debug_form {
            form.respond(action);
            cx.notify();
        } else {
            self.modeless_vba_form_action(instance, action, window, cx);
        }
        if command_target.is_some() {
            cx.stop_propagation();
        }
    }

    fn modeless_form_key_press(
        &mut self, key: &Keystroke, window: &mut Window, cx: &mut Context<Self>,
    ) -> bool {
        use gpui_kit::EntityInputHandler as _;

        if key.modifiers.alt || key.modifiers.platform {
            return false;
        }
        let Some(code) = forms_character(key).filter(|&code| form_text_key_code(code) || key.modifiers.control || code == 27) else {
            return false;
        };
        let Some(form) = self.wb().panels.vba_inspector.as_ref()
            .and_then(|panel| panel.modeless_input_form(window))
        else { return false };
        let instance = form.instance;
        let Some(index) = form.focused_control(window, cx) else { return false };
        let control = &form.model.controls[index];
        if !control.kind.supports_text_key_press() || !form.model.control_enabled(index) || control.editing.locked {
            return false;
        }
        let Some(input) = form.inputs.get(index).and_then(Option::as_ref) else { return false };
        let input = input.active(control.editing.multiline);
        let marked = if let Some(state) = input.as_textarea() {
            state.update(cx, |state, cx| state.marked_text_range(window, cx).is_some())
        } else if let Some(state) = input.as_input() {
            state.update(cx, |state, cx| state.marked_text_range(window, cx).is_some())
        } else {
            return false;
        };
        if marked {
            return false;
        }
        let returned = self.modeless_key_decision(instance, Some(index), code, None, window, cx);
        if returned == 0 {
            return true;
        }
        let target = self.wb().panels.vba_inspector.as_ref()
            .and_then(|panel| panel.modeless_forms.get(&instance))
            .filter(|form| form.focused_control(window, cx) == Some(index) && form.model.control_enabled(index))
            .and_then(|form| {
                let control = &form.model.controls[index];
                let input = form.inputs.get(index)?.as_ref()?;
                (control.kind.supports_text_key_press() && !control.editing.locked)
                    .then(|| input.active(control.editing.multiline))
            });
        let Some(input) = target else { return true };
        if returned == code || !form_text_key_code(returned) {
            return false;
        }
        if returned == 8 {
            window.dispatch_action(Box::new(Backspace), cx);
        } else if let Some(character) = form_text_character(returned) {
            replace_form_input(&input, character, window, cx);
        }
        true
    }

    fn modeless_key_decision(
        &mut self, instance: u64, control: Option<usize>, code: i16, shift: Option<i16>,
        window: &mut Window, cx: &mut Context<Self>,
    ) -> i16 {
        let result = Arc::new(AtomicI16::new(0));
        let action = ModalFormAction::KeyInput { control, code, shift, result: Arc::clone(&result) };
        self.modeless_vba_form_action(instance, action, window, cx);
        result.load(Ordering::Relaxed)
    }

    fn program_selection_key(
        &mut self, key: &Keystroke, window: &mut Window, cx: &mut Context<Self>,
    ) -> bool {
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else { return false };
        let is_modal = panel.debug_form.is_some() && panel.native_modeless_form(window).is_none();
        let Some(form) = panel.program_form_at_mut(window) else { return false };
        let Some(index) = form.focused_control(window, cx) else { return false };
        let control = &form.model.controls[index];
        if matches!(control.kind, ControlKind::ComboBox { editable: true }) {
            return false;
        }
        let Some(action) = selection_keys(control).and_then(|keys| keys.action(key))
        else { return false };
        if is_modal {
            let Some(code) = forms_key_code(&key.key) else { return false };
            form.respond(ModalFormAction::SelectionKey {
                index, code, shift: forms_shift_state(key.modifiers), action,
            });
            return true;
        }
        // Modeless KeyDown has already run synchronously in program_form_key_down.
        let instance = form.instance;
        let action = if let Some(character) = action.list_character() {
            if character.len_utf16() != 1 {
                return false;
            }
            let returned = self.modeless_key_decision(
                instance, Some(index), character as u16 as i16, None, window, cx,
            );
            let Some(action) = action.after_list_press(returned) else { return true };
            action
        } else {
            action
        };
        if self.wb().panels.vba_inspector.as_ref()
            .and_then(|panel| panel.modeless_input_form(window))
            .is_some_and(|form| form.instance == instance && form.focused_control(window, cx) == Some(index))
        {
            self.modeless_vba_form_action(instance, ModalFormAction::Control(index, action), window, cx);
        }
        true
    }

    fn modal_form_key_press(
        &mut self, key: &Keystroke, window: &mut Window, cx: &mut Context<Self>,
    ) -> bool {
        if key.modifiers.alt || key.modifiers.control || key.modifiers.platform {
            return false;
        }
        let Some(code) = forms_character(key).filter(|&code| form_text_key_code(code)) else { return false };
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else { return false };
        if panel.native_modeless_form(window).is_some() {
            return false;
        }
        let Some(form) = &mut panel.debug_form else { return false };
        let Some(mut input) = form.text_key(code, window, cx) else { return false };
        input.down = forms_key_code(&key.key).map(|vk| (vk, forms_shift_state(key.modifiers)));
        form.respond(ModalFormAction::TextKey(input));
        true
    }

    fn focus_next_modeless_form(
        &mut self,
        backwards: bool,
        window: &Window,
        cx: &mut Context<Self>,
    ) -> bool {
        use std::ops::Bound::{Excluded, Unbounded};

        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return false;
        };
        let native = panel.native_modeless_form(window);
        let Some(current) = native.or_else(|| panel.inline_modeless_form()).filter(|_| panel.debug_form.is_none()) else {
            return false;
        };
        let forms = &panel.modeless_forms;
        let first_focus = |(&id, form): (&u64, &ModalFormPrompt)| {
            if form.native_window.is_some() != native.is_some() {
                return None;
            }
            let target = form_tab_target(&form.model, None, backwards)?;
            form.control_focus_at(target, cx).map(|focus| (id, target, focus))
        };
        let next = if backwards {
            forms.range(..current).rev()
                .chain(forms.range((Excluded(current), Unbounded)).rev())
                .find_map(first_focus)
        } else {
            forms.range((Excluded(current), Unbounded))
                .chain(forms.range(..current))
                .find_map(first_focus)
        };
        let Some((id, index, focus)) = next else {
            return false;
        };
        let editor = cx.entity().downgrade();
        if let Some(handle) = forms[&id].native_window {
            // A tab handler may hide or unload either form. Recheck both
            // identities after releasing the current window and editor.
            let source = window.window_handle();
            cx.defer(move |cx| {
                let _ = handle.update(cx, |_, target, cx| {
                    let Some(owner) = editor.upgrade() else { return };
                    let Some(panel) = owner.read(cx).wb().panels.vba_inspector.as_ref() else { return };
                    if panel.debug_form.is_some()
                        || panel.modeless_forms.get(&current).and_then(|form| form.native_window) != Some(source)
                    {
                        return;
                    }
                    let Some(form) = panel.modeless_forms.get(&id) else { return };
                    if form.native_window != Some(handle)
                        || form_tab_target(&form.model, None, backwards) != Some(index)
                        || form.control_focus_at(index, cx).as_ref() != Some(&focus)
                    {
                        return;
                    }
                    let selection = form_selection_input(&form.model, &form.inputs, index, FormFocusSelection::Tab);
                    crate::shell::front::focus_tool_window(target);
                    apply_form_input_selection(selection, FormFocusSelection::Tab, cx);
                    focus.focus(target, cx);
                });
            });
            return true;
        }
        panel.active_modeless_form = Some(id);
        window.on_next_frame(move |window, cx| {
            let live = editor.upgrade().and_then(|editor| {
                let panel = editor.read(cx).wb().panels.vba_inspector.as_ref()?;
                if panel.active_modeless_form != Some(id) || panel.debug_form.is_some() {
                    return None;
                }
                let form = panel.modeless_forms.get(&id)?;
                if !form.model.control_enabled(index) {
                    return None;
                }
                let focus = form.control_focus_at(index, cx)?;
                let selection = form_selection_input(&form.model, &form.inputs, index, FormFocusSelection::Tab);
                Some((focus, selection))
            });
            if let Some((current, selection)) = live && current == focus {
                apply_form_input_selection(selection, FormFocusSelection::Tab, cx);
                focus.focus(window, cx);
            }
        });
        cx.notify();
        true
    }

    fn inspected_vba_form_action(
        &mut self,
        index: usize,
        action: ControlAction,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        if let Some((id, form)) = self.wb().panels.vba_inspector.as_ref().and_then(|panel| {
            let id = panel.native_modeless_form(window)?;
            Some((id, panel.modeless_forms.get(&id)?))
        }) {
            let action = form.action(index, action, window, cx);
            self.modeless_vba_form_action(id, action, window, cx);
            return;
        }
        if let Some(form) = self.wb_mut().panels.vba_inspector.as_mut()
            .and_then(|panel| panel.debug_form.as_mut())
        {
            form.respond(form.action(index, action, window, cx));
            cx.notify();
            return;
        }
        if let Some((id, form)) = self.wb().panels.vba_inspector.as_ref()
            .filter(|panel| panel.live.is_none()).and_then(|panel| {
                let id = panel.inline_modeless_form()?;
                Some((id, panel.modeless_forms.get(&id)?))
            })
        {
            let action = form.action(index, action, window, cx);
            self.modeless_vba_form_action(id, action, window, cx);
            return;
        }
        let focus_row = match action {
            ControlAction::SelectTab { row, focus: true } => Some(row),
            _ => None,
        };
        let selection = self.vba_current_selection();
        let Some(mut form) = self
            .wb_mut()
            .panels
            .vba_inspector
            .as_mut()
            .and_then(|panel| panel.live.take())
        else {
            return;
        };
        if let Err(blocked) = form.finish_combo_edit(Some(index)) {
            form.message = text("xlsx.vba-form-match-required").to_string();
            refocus_combo_input(&form, blocked, window, cx);
            self.return_form(form, false, window, cx);
            return;
        }
        if form.message == text("xlsx.vba-form-match-required") {
            form.message.clear();
        }
        form.sync_active_control(window, cx);
        form.runner.set_selection(selection.clone());
        let mut events = self.wb_mut().panels.vba_events.take();
        if let Some(events) = &events {
            events.runtime.set_selection(selection);
        }
        let close = match form.control_action(&mut self.document, index, action, &mut events) {
            Ok(close) => close,
            Err(error) => {
                form.message = error;
                false
            }
        };
        let focus = focus_row
            .filter(|&row| {
                !close
                    && form
                        .model
                        .controls
                        .get(index)
                        .and_then(|control| control.tabs.as_ref())
                        .is_some_and(|tabs| tabs.selected == row as i32)
            })
            .and_then(|_| form.control_focus_at(index, cx));
        self.apply_vba_selection(events.as_ref().map_or_else(
            || form.runner.selection(),
            |events| events.runtime.selection(),
        ));
        self.wb_mut().panels.vba_events = events;
        self.return_form(form, close, window, cx);
        if let Some(handle) = focus {
            handle.focus(window, cx);
        }
    }

    pub(crate) fn close_inspected_vba_form(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        if let Some(id) = self.wb().panels.vba_inspector.as_ref()
            .and_then(|panel| panel.native_modeless_form(window))
        {
            self.modeless_vba_form_action(id, ModalFormAction::Close, window, cx);
            return;
        }
        if let Some(form) = self.wb_mut().panels.vba_inspector.as_mut()
            .and_then(|panel| panel.debug_form.as_mut())
        {
            form.respond(ModalFormAction::Close);
            cx.notify();
            return;
        }
        if let Some(id) = self.wb().panels.vba_inspector.as_deref()
            .filter(|panel| panel.live.is_none()).and_then(super::VbaInspector::inline_modeless_form)
        {
            self.modeless_vba_form_action(id, ModalFormAction::Close, window, cx);
            return;
        }
        let selection = self.vba_current_selection();
        let Some(mut form) = self
            .wb_mut()
            .panels
            .vba_inspector
            .as_mut()
            .and_then(|panel| panel.live.take())
        else {
            return;
        };
        if let Err(blocked) = form.finish_combo_edit(None) {
            form.message = text("xlsx.vba-form-match-required").to_string();
            refocus_combo_input(&form, blocked, window, cx);
            self.return_form(form, false, window, cx);
            return;
        }
        form.sync_active_control(window, cx);
        form.runner.set_selection(selection.clone());
        let mut events = self.wb_mut().panels.vba_events.take();
        if let Some(events) = &events {
            events.runtime.set_selection(selection);
        }
        let close = match form.close(&mut self.document, 0, &mut events) {
            Ok(close) => close,
            Err(error) => {
                form.message = error;
                false
            }
        };
        self.apply_vba_selection(events.as_ref().map_or_else(
            || form.runner.selection(),
            |events| events.runtime.selection(),
        ));
        self.wb_mut().panels.vba_events = events;
        self.return_form(form, close, window, cx);
    }

    pub(crate) fn unload_hidden_vba_form(&mut self, window: &mut Window, cx: &mut Context<Self>) {
        let selection = self.vba_current_selection();
        let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() else {
            return;
        };
        let name = panel.modules[panel.selected].name.to_lowercase();
        let Some(mut form) = panel.hidden_forms.remove(&name) else {
            return;
        };
        form.runner.set_selection(selection.clone());
        let mut events = self.wb_mut().panels.vba_events.take();
        if let Some(events) = &events {
            events.runtime.set_selection(selection);
        }
        form.model.visibility.hide_requested = false;
        let close = match form.close(&mut self.document, 1, &mut events) {
            Ok(close) => close,
            Err(error) => {
                form.message = error;
                false
            }
        };
        self.apply_vba_selection(events.as_ref().map_or_else(
            || form.runner.selection(),
            |events| events.runtime.selection(),
        ));
        self.wb_mut().panels.vba_events = events;
        if !close {
            form.model.visibility.hide_requested = true;
        }
        self.return_form(form, close, window, cx);
    }

    fn return_form(
        &mut self,
        mut form: LiveForm,
        close: bool,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let mut close = close;
        if !close && form.model.visibility.hide_requested {
            let mut events = self.wb_mut().panels.vba_events.take();
            match form.deactivate_for_hide(&mut self.document, &mut events) {
                Ok(unloaded) => close = unloaded,
                Err(error) => form.message = error,
            }
            self.apply_vba_selection(events.as_ref().map_or_else(
                || form.runner.selection(),
                |events| events.runtime.selection(),
            ));
            self.wb_mut().panels.vba_events = events;
        }
        let mut requested_focus = None;
        if let Some(panel) = self.wb_mut().panels.vba_inspector.as_mut() {
            if close {
                if form.model.abrupt_end {
                    panel.hidden_forms.clear();
                }
                panel
                    .output
                    .update(cx, |output, cx| output.set_value(form.message, window, cx));
            } else if form.model.visibility.hide_requested {
                panel.output.update(cx, |output, cx| {
                    output.set_value(form.message.clone(), window, cx)
                });
                panel
                    .hidden_forms
                    .insert(form.model.name.to_lowercase(), form);
            } else {
                form.sync_control_widgets(window, cx);
                let mut switched_focus = None;
                for (index, (control, input)) in
                    form.model.controls.iter().zip(&form.inputs).enumerate()
                {
                    let (Some(input), Some(text)) = (input, control.input_text()) else {
                        continue;
                    };
                    let active = input.active(control.editing.multiline);
                    if input.multiline.is_some()
                        && input
                            .active(!control.editing.multiline)
                            .focus_handle(cx)
                            .is_focused(window)
                    {
                        switched_focus = Some((index, active.focus_handle(cx)));
                    }
                    if let Some(textarea) = active.as_textarea() {
                        let value = normalized_lines(&text);
                        let wraps = control.editing.caption_wrap.unwrap_or(true);
                        let changed = input.wraps.replace(wraps) != wraps;
                        textarea.update(cx, |state, cx| {
                            if changed {
                                state.set_soft_wrap(wraps, window, cx);
                            }
                            if state.value().as_str() != value {
                                state.set_value(value, window, cx);
                            }
                        });
                    } else if input.single.read(cx).value().as_str() != text.as_ref() {
                        input
                            .single
                            .update(cx, |state, cx| {
                                state.set_value(text.as_ref(), window, cx);
                                if let Some(range) = control.list.as_ref().and_then(|list| list.completion_selection()) {
                                    state.set_selected_range(range, cx);
                                }
                            });
                    }
                }
                for (control, slider) in form.model.controls.iter().zip(&form.scrollbars) {
                    if let (ControlKind::Numeric(settings), Some(slider)) = (control.kind, slider) {
                        let fraction = settings.fraction(control.numeric_value());
                        if slider.read(cx).value().start() != fraction {
                            slider.update(cx, |slider, cx| slider.set_value(fraction, window, cx));
                        }
                    }
                }
                requested_focus = form.take_requested_focus(cx).or(switched_focus);
                panel.live = Some(form);
            }
        }
        self.schedule_vba_form_focus(requested_focus, window, cx);
        self.sync_shape_formulas(cx);
        self.sync_peers(cx);
        cx.notify();
    }

    fn schedule_vba_form_focus(
        &self,
        requested: Option<(usize, FocusHandle)>,
        window: &Window,
        cx: &Context<Self>,
    ) {
        let Some((index, focus)) = requested else {
            return;
        };
        let editor = cx.entity().downgrade();
        window.on_next_frame(move |window, cx| {
            let Some(editor) = editor.upgrade() else {
                return;
            };
            let current = editor
                .read(cx)
                .wb()
                .panels
                .vba_inspector
                .as_ref()
                .and_then(|panel| panel.live.as_ref())
                .filter(|form| form.model.controls.get(index).is_some())
                .filter(|form| form.model.control_enabled(index))
                .and_then(|form| form.control_focus_at(index, cx));
            if current.as_ref() == Some(&focus) {
                focus.focus(window, cx);
            }
        });
    }
}

fn refocus_combo_input(form: &LiveForm, index: usize, window: &mut Window, cx: &mut App) {
    if let Some(Some(input)) = form.inputs.get(index) {
        let focus = input.single.read(cx).focus_handle(cx);
        window.defer(cx, move |window, cx| focus.focus(window, cx));
    }
}

fn caption_content(control: &crate::vba_host::RuntimeControl) -> AnyElement {
    let caption = accelerated_caption(&control.caption, control.editing.accelerator);
    let Some(picture) = control.editing.caption_picture.as_deref() else {
        return caption.into_any_element();
    };
    let Some(raster) = &picture.raster else { return caption.into_any_element() };
    let (width, height) = picture.natural_size();
    let image = img(raster.clone()).w(points(width)).h(points(height)).flex_shrink_0();
    let position = control.editing.picture_position.unwrap_or(7);
    let group = div().flex().relative().items_center().justify_center().overflow_hidden();
    if position == 12 {
        return group.child(image).child(div().absolute().child(caption)).into_any_element();
    }
    let group = if position >= 6 { group.flex_col() } else { group };
    let group = match position % 3 {
        0 => group.items_start(),
        2 => group.items_end(),
        _ => group,
    };
    if matches!(position, 3..=5 | 9..=11) {
        group.child(caption).child(image).into_any_element()
    } else {
        group.child(image).child(caption).into_any_element()
    }
}

fn points(value: f64) -> Pixels {
    px((value * 4. / 3.) as f32)
}

fn list_option_icon(selected: bool, multi: bool) -> &'static str {
    match (selected, multi) {
        (true, false) => "radio_button_checked",
        (false, false) => "radio_button_unchecked",
        (true, true) => "check_box",
        (false, true) => "check_box_outline_blank",
    }
}

#[derive(Clone, Copy)]
enum SelectionKeys {
    OptionButton,
    Numeric { scrollbar: bool },
    Tabs,
    List { multi: bool, search: bool },
}

fn selection_keys(control: &crate::vba_host::RuntimeControl) -> Option<SelectionKeys> {
    if control.kind == ControlKind::OptionButton {
        return Some(SelectionKeys::OptionButton);
    }
    if let ControlKind::Numeric(settings) = control.kind {
        return Some(SelectionKeys::Numeric { scrollbar: settings.large_change.is_some() });
    }
    if let Some(tabs) = &control.tabs {
        return (tabs.style != 2).then_some(SelectionKeys::Tabs);
    }
    if matches!(control.kind, ControlKind::ComboBox { editable: true }) {
        return None;
    }
    control.list.as_ref().map(|list| SelectionKeys::List {
        multi: list.is_multi_select(),
        search: list.matches_typing(),
    })
}

impl SelectionKeys {
    fn action(self, key: &Keystroke) -> Option<ControlAction> {
        if let Self::List { multi, search } = self {
            return list_selection_key(key, multi, search);
        }
        if key.modifiers.alt || key.modifiers.platform || key.modifiers.shift {
            return None;
        }
        if let Self::OptionButton = self {
            if key.modifiers.control { return None; }
            let forward = match key.key.as_str() {
                "left" | "up" => false,
                "right" | "down" => true,
                _ => return None,
            };
            return Some(ControlAction::NavigateOption { forward });
        }
        if let Self::Numeric { scrollbar } = self {
            if key.modifiers.control {
                return None;
            }
            let forward = match key.key.as_str() {
                "right" => true,
                "left" => false,
                "up" => !scrollbar,
                "down" => scrollbar,
                "pageup" | "pagedown" if scrollbar => {
                    return Some(ControlAction::Step { forward: key.key == "pagedown", page: true });
                }
                "home" | "end" if scrollbar => {
                    return Some(ControlAction::ScrollBoundary { end: key.key == "end" });
                }
                _ => return None,
            };
            return Some(ControlAction::Step { forward, page: false });
        }
        let (forward, boundary) = match (key.modifiers.control, key.key.as_str()) {
            (false, "left" | "up") | (true, "pageup") => (false, false),
            (false, "right" | "down") | (true, "pagedown") => (true, false),
            (false, "home") => (false, true),
            (false, "end") => (true, true),
            _ => return None,
        };
        Some(ControlAction::NavigateTabs { forward, boundary })
    }
}

fn list_selection_key(key: &Keystroke, multi: bool, search: bool) -> Option<ControlAction> {
    if key.modifiers.alt {
        return None;
    }
    let gesture = list_selection_modifiers(key.modifiers);
    Some(match key.key.as_str() {
        "space" | " " if multi => ControlAction::SelectFocusedListRow(gesture),
        "up" | "down" | "home" | "end" => ControlAction::MoveListFocus {
            forward: matches!(key.key.as_str(), "down" | "end"),
            boundary: matches!(key.key.as_str(), "home" | "end"),
            gesture: if matches!(gesture, ListSelectionGesture::Toggle) {
                ListSelectionGesture::Focus
            } else {
                gesture
            },
        },
        _ if search && !key.modifiers.control && !key.modifiers.platform => {
            let mut chars = key.key_char.as_deref()?.chars();
            let character = chars.next()?;
            if character.is_control() || chars.next().is_some() {
                return None;
            }
            ControlAction::SearchList(character)
        }
        _ => return None,
    })
}

fn list_selection_modifiers(modifiers: Modifiers) -> ListSelectionGesture {
    if modifiers.shift {
        ListSelectionGesture::Extend
    } else if modifiers.control || modifiers.platform {
        ListSelectionGesture::Toggle
    } else {
        ListSelectionGesture::Select
    }
}

fn image_effect_border(effect: u8) -> Option<Div> {
    let highlight = rgb(crate::vba_host::form_color_rgb(0x8000_0014).unwrap_or(0xffffff));
    let shadow = rgb(crate::vba_host::form_color_rgb(0x8000_0010).unwrap_or(0x808080));
    let layers: &[(Rgba, Rgba)] = match effect {
        1 => &[(highlight, shadow)],
        2 => &[(shadow, highlight)],
        3 => &[(shadow, highlight), (highlight, shadow)],
        6 => &[(highlight, shadow), (shadow, highlight)],
        _ => return None,
    };
    let mut border = div().absolute().inset_0();
    for (index, &(upper, lower)) in layers.iter().enumerate() {
        let inset = px(index as f32);
        border = border
            .child(
                div()
                    .absolute()
                    .top(inset)
                    .left(inset)
                    .right(inset)
                    .h(px(1.))
                    .bg(upper),
            )
            .child(
                div()
                    .absolute()
                    .top(inset)
                    .left(inset)
                    .bottom(inset)
                    .w(px(1.))
                    .bg(upper),
            )
            .child(
                div()
                    .absolute()
                    .bottom(inset)
                    .left(inset)
                    .right(inset)
                    .h(px(1.))
                    .bg(lower),
            )
            .child(
                div()
                    .absolute()
                    .top(inset)
                    .bottom(inset)
                    .right(inset)
                    .w(px(1.))
                    .bg(lower),
            );
    }
    Some(border)
}

fn image_placement(picture: &FormPicture, width: f64, height: f64) -> (f64, f64, f64, f64) {
    let (original_width, original_height) = picture.natural_size();
    let (image_width, image_height) = match picture.size_mode {
        1 => (width, height),
        3 => {
            let scale = (width / original_width).min(height / original_height);
            (original_width * scale, original_height * scale)
        }
        _ => (original_width, original_height),
    };
    let (horizontal, vertical) = match picture.alignment {
        0 => (0., 0.),
        1 => (1., 0.),
        3 => (0., 1.),
        4 => (1., 1.),
        _ => (0.5, 0.5),
    };
    (
        (width - image_width) * horizontal,
        (height - image_height) * vertical,
        image_width,
        image_height,
    )
}

fn image_tile_indices(
    anchor: Pixels,
    step: Pixels,
    start: Pixels,
    extent: Pixels,
) -> std::ops::Range<i32> {
    if extent <= Pixels::ZERO || step <= Pixels::ZERO {
        return 0..0;
    }
    let first = f32::from(start - anchor) / f32::from(step);
    let past = f32::from(start + extent - anchor) / f32::from(step);
    first.floor() as i32..past.ceil() as i32
}

fn tiled_image(picture: &FormPicture, placement: (f64, f64, f64, f64)) -> Option<AnyElement> {
    let (left, top, width, height) = placement;
    if width <= 0. || height <= 0. {
        return None;
    }
    let (raster, (columns, rows)) = picture.repeated_image()?;
    // A repeat period smaller than a logical pixel cannot be shown distinctly.
    let block_size = size(
        points(width * f64::from(columns)).max(px(1.)),
        points(height * f64::from(rows)).max(px(1.)),
    );
    Some(
        canvas(
            |_, _, _| {},
            move |bounds, _, window, _| {
                let visible = bounds.intersect(&window.content_mask().bounds);
                let anchor = bounds.origin + point(points(left), points(top));
                let columns = image_tile_indices(
                    anchor.x,
                    block_size.width,
                    visible.origin.x,
                    visible.size.width,
                );
                let rows = image_tile_indices(
                    anchor.y,
                    block_size.height,
                    visible.origin.y,
                    visible.size.height,
                );
                for row in rows {
                    for column in columns.clone() {
                        let origin = anchor
                            + point(
                                block_size.width * column as f32,
                                block_size.height * row as f32,
                            );
                        let tile = Bounds::new(origin, block_size);
                        let _ = window.paint_image(
                            visible,
                            tile,
                            Corners::default(),
                            raster.clone(),
                            0,
                            false,
                        );
                    }
                }
            },
        )
        .absolute()
        .size_full()
        .into_any_element(),
    )
}

fn list_column_row(columns: impl IntoIterator<Item = (SharedString, f64)>) -> Div {
    gpui_kit::component::h_flex()
        .min_w_0()
        .children(columns.into_iter().map(|(text, width)| {
            div()
                .flex_none()
                .w(points(width))
                .overflow_hidden()
                .whitespace_nowrap()
                .child(text)
        }))
}

fn list_heading_row(columns: impl IntoIterator<Item = (SharedString, f64)>) -> Div {
    list_column_row(columns)
        .flex_none()
        .py_1()
        .bg(rgb(0xe6e6e6))
        .text_color(rgb(0x202020))
        .border_b_1()
        .border_color(rgb(0x929292))
}

struct FormView<'a> {
    instance: Option<u64>,
    model: &'a RuntimeForm,
    inputs: &'a [Option<FormInput>],
    scrollbars: &'a [Option<Entity<SliderState>>],
    control_focus: &'a [Option<FocusHandle>],
}

fn render_form_page(
    form: &FormView<'_>,
    index: usize,
    page: usize,
    surface: Div,
    pointer: &Rc<PointerLayout>,
    cx: &mut Context<BaseEditor>,
) -> Div {
    let Some(transition) =
        form.model
            .visibility
            .page_transitions
            .get(&index)
            .filter(|transition| {
                transition.incoming == page && transition.started.elapsed() < transition.duration
            })
    else {
        return render_controls(form, Some(page), surface, pointer, cx);
    };
    let direction = transition.direction;
    let duration = transition.duration;
    let generation = transition.generation;
    let background = cx.theme().background;
    let outgoing = render_controls(
        form,
        Some(transition.outgoing),
        div().absolute().size_full().bg(background),
        &Rc::new(PointerLayout::default()),
        cx,
    );
    let incoming = render_controls(
        form,
        Some(page),
        div().absolute().size_full().bg(background),
        pointer,
        cx,
    );
    let outgoing = if transition.push {
        outgoing
            .with_animation(
                SharedString::from(format!("vba-page-out-{index}-{generation}")),
                Animation::new(duration),
                move |page, progress| {
                    page.left(relative(-f32::from(direction.0) * progress))
                        .top(relative(-f32::from(direction.1) * progress))
                },
            )
            .into_any_element()
    } else {
        outgoing.into_any_element()
    };
    surface.child(outgoing).child(incoming.with_animation(
        SharedString::from(format!("vba-page-in-{index}-{generation}")),
        Animation::new(duration),
        move |page, progress| {
            page.left(relative(f32::from(direction.0) * (1. - progress)))
                .top(relative(f32::from(direction.1) * (1. - progress)))
        },
    ))
}

fn display_picture(picture: &FormPicture, width: f64, height: f64) -> Option<AnyElement> {
    let raster = picture.raster.as_ref()?;
    let placement = image_placement(picture, width, height);
    if picture.tiled {
        return tiled_image(picture, placement);
    }
    let (left, top, width, height) = placement;
    Some(img(raster.clone())
        .absolute()
        .left(points(left))
        .top(points(top))
        .w(points(width))
        .h(points(height))
        .object_fit(ObjectFit::Fill)
        .into_any_element())
}

fn render_controls(
    form: &FormView<'_>,
    parent: Option<usize>,
    mut surface: Div,
    pointer: &Rc<PointerLayout>,
    cx: &mut Context<BaseEditor>,
) -> Div {
    if parent.is_none() {
        surface = surface.children(display_picture(
            &form.model.visibility.background, form.model.width, form.model.height,
        ));
    }
    let viewport = form.model.viewport(parent);
    let size = form.model.viewport_size(parent);
    let offset @ [scroll_x, scroll_y] = viewport.offset(size);
    if viewport.bars != 0 && parent.is_none_or(|index| form.model.control_enabled(index)) {
        surface = surface.on_scroll_wheel(cx.listener(move |editor, event: &ScrollWheelEvent, window, cx| {
            let delta = event.delta.pixel_delta(px(20.));
            let to_points = 72. / 96.;
            let mut delta = [-f64::from(f32::from(delta.x)) * to_points, -f64::from(f32::from(delta.y)) * to_points];
            if viewport.bars == 1 && delta[0] == 0. {
                delta.swap(0, 1);
            }
            if viewport.scroll(size, delta) != offset {
                editor.scroll_inspected_form_viewport(parent, delta, window, cx);
                cx.stop_propagation();
            }
        }));
    }
    for (index, control) in form.model.controls.iter().enumerate() {
        if !control.visible
            || control.state == FormControlState::Detached
            || control.parent != parent
        {
            continue;
        }
        let tab = match control.kind {
            ControlKind::TabStrip => Some(-1),
            ControlKind::MultiPage => Some(control.tabs.as_ref().map_or(-1, |tabs| tabs.selected)),
            _ => None,
        };
        let bounds = pointer.track(index, tab);
        let disabled = !form.model.control_enabled(index);
        let child = match control.kind {
            ControlKind::Frame => render_controls(
                form,
                Some(index),
                div()
                    .relative()
                    .size_full()
                    .overflow_hidden()
                    .border_1()
                    .border_color(rgb(0x929292))
                    .child(div().text_xs()
                        .when_some(control.editing.font.as_ref(), |caption, font| font.caption(caption, 4. / 3.))
                        .child(control.caption.clone())),
                pointer,
                cx,
            )
            .into_any_element(),
            ControlKind::Label => div()
                .id(("vba-form-label", index))
                .size_full()
                .text_align(control.editing.text_align.rendered())
                .when_some(control.editing.font.as_ref(), |label, font| font.caption(label, 4. / 3.))
                .overflow_hidden()
                .when(control.editing.caption_wrap == Some(false), |label| {
                    label.whitespace_nowrap()
                })
                .child(caption_content(control))
                .when(!disabled, |element| {
                    element.on_click(cx.listener(move |editor, _, window, cx| {
                        editor.inspected_vba_form_action(index, ControlAction::Click, window, cx);
                    }))
                })
                .into_any_element(),
            ControlKind::Image => {
                let Some(picture) = &control.picture else {
                    continue;
                };
                let mut target = div()
                    .id(("vba-form-image", index))
                    .relative()
                    .size_full()
                    .overflow_hidden()
                    .when(picture.opaque, |element| {
                        element
                            .bg(rgb(crate::vba_host::form_color_rgb(picture.back_color)
                                .unwrap_or(0xf0f0f0)))
                    })
                    .when(picture.bordered, |element| {
                        element
                            .border_1()
                            .border_color(rgb(crate::vba_host::form_color_rgb(
                                picture.border_color,
                            )
                            .unwrap_or(0x646464)))
                    })
                    .on_click(cx.listener(move |editor, _, window, cx| {
                        editor.inspected_vba_form_action(index, ControlAction::Click, window, cx);
                    }));
                target = target.children(display_picture(picture, control.width, control.height));
                target
                    .children(image_effect_border(picture.special_effect))
                    .into_any_element()
            }
            ControlKind::Button(_) => action_button(("vba-form-command", index))
                .accessibility_label(control.caption.clone())
                .child(
                    div()
                        .min_w_0()
                        .overflow_hidden()
                        .when_some(control.editing.font.as_ref(), |label, font| font.caption(label, 4. / 3.))
                        .when(control.editing.caption_wrap != Some(true), |label| {
                            label.whitespace_nowrap()
                        })
                        .child(caption_content(control)),
                )
                .disabled(disabled)
                .w_full()
                .h_full()
                .on_click(cx.listener(move |editor, _, window, cx| {
                    editor.inspected_vba_form_action(index, ControlAction::Click, window, cx);
                }))
                .into_any_element(),
            ControlKind::TextBox | ControlKind::RefEdit => {
                let Some(input) = form.inputs[index].as_ref() else {
                    continue;
                };
                if control.editing.multiline
                    && let Some(textarea) = input.multiline.as_ref()
                {
                    Textarea::new(textarea)
                        .h(points(control.height))
                        .when_some(control.editing.font.as_ref(), |field, font| font.caption(field, 4. / 3.))
                        .disabled(disabled)
                        .readonly(control.editing.locked)
                        .text_align(control.editing.text_align.rendered())
                        .aria_label(control.name.clone())
                        .into_any_element()
                } else {
                    let field = Input::new(&input.single)
                        .when_some(control.editing.font.as_ref(), |field, font| font.caption(field, 4. / 3.))
                        .disabled(disabled)
                        .readonly(control.editing.locked)
                        .text_align(control.editing.text_align.rendered())
                        .aria_label(control.name.clone());
                    if control.kind == ControlKind::RefEdit {
                        let target = input.single.clone();
                        gpui_kit::component::h_flex()
                            .size_full()
                            .child(div().min_w_0().flex_1().child(field))
                            .child(
                                action_button(("vba-form-refedit-pick", index))
                                    .label("…")
                                    .disabled(disabled || control.editing.locked)
                                    .on_click(cx.listener(move |editor, _, window, cx| {
                                        editor.start_local_sheet_range_pick(
                                            target.clone(),
                                            window,
                                            cx,
                                        );
                                    })),
                            )
                            .into_any_element()
                    } else {
                        field.into_any_element()
                    }
                }
            }
            ControlKind::ListBox => {
                let Some(list) = &control.list else { continue };
                let mut items = div()
                    .id(("vba-form-list", index))
                    .flex()
                    .flex_col()
                    .flex_1()
                    .min_h_0()
                    .overflow_scroll();
                let widths = list.display_widths(control.width);
                let headings = list.visible_headers().map(|headings| {
                    list_heading_row(widths.iter().map(|&(column, width)| {
                        (SharedString::from(headings.get(column).cloned().unwrap_or_default()), width)
                    })).when_some(control.editing.font.as_ref(), |row, font| font.caption(row, 4. / 3.))
                });
                for row in 0..list.items.len() {
                    let id = SharedString::from(format!("vba-form-list-{index}-row-{row}"));
                    let selected = list.row_is_selected(row);
                    let multi = list.is_multi_select();
                    let focused = multi && list.selected == Some(row);
                    let focus = form
                        .control_focus
                        .get(index)
                        .and_then(Option::as_ref)
                        .cloned()
                        .filter(|_| multi);
                    let button = if selected && !list.show_option_buttons() {
                        primary_button(id)
                    } else {
                        action_button(id)
                    };
                    items = items.child(
                        button
                            .accessibility_label(list.row_label(row))
                            .child(list_column_row(widths.iter().map(|&(column, width)| {
                                (
                                    SharedString::from(list.row_cell(row, column).to_owned()),
                                    width,
                                )
                            })).when_some(control.editing.font.as_ref(), |row, font| font.caption(row, 4. / 3.)))
                            .when(list.show_option_buttons(), |button| {
                                button.icon(Material(list_option_icon(selected, multi)))
                            })
                            .when(focused, |button| {
                                button.border_1().border_color(rgb(0x7293c8))
                            })
                            .min_w_full()
                            .flex_none()
                            .disabled(disabled)
                            .on_click(cx.listener(
                                move |editor, event: &ClickEvent, window, cx| {
                                    if let Some(focus) = &focus {
                                        focus.focus(window, cx);
                                    }
                                    editor.inspected_vba_form_action(
                                        index,
                                        ControlAction::SelectListRow(
                                            row,
                                            list_selection_modifiers(event.modifiers()),
                                        ),
                                        window,
                                        cx,
                                    );
                                },
                            )),
                    );
                }
                v_flex()
                    .size_full()
                    .overflow_hidden()
                    .border_1()
                    .border_color(rgb(0x929292))
                    .children(headings)
                    .child(items)
                    .into_any_element()
            }
            ControlKind::ComboBox { editable } => {
                let Some(list) = &control.list else { continue };
                let button_width = if editable { 26. } else { 0. };
                let list_width =
                    list.drop_down_width(control.width, f64::from(button_width) * 0.75);
                let label = if editable {
                    String::new()
                } else {
                    list.text().into_owned()
                };
                let widths = list.display_widths(list_width);
                let mut items = Vec::with_capacity(list.items.len() + 1);
                if let Some(headings) = list.visible_headers() {
                    let columns = widths.iter().map(|&(column, width)| {
                        (SharedString::from(headings.get(column).cloned().unwrap_or_default()), width)
                    }).collect::<Vec<_>>();
                    let font = control.editing.font.clone();
                    let mut heading = DropdownItem::new(headings.join(" ")).disabled(true);
                    heading.content = Some(ItemContent::Custom(Rc::new(move || {
                        list_heading_row(columns.iter().cloned())
                            .when_some(font.as_ref(), |row, font| font.caption(row, 4. / 3.))
                            .into_any_element()
                    })));
                    items.push(heading);
                }
                items.extend((0..list.items.len())
                    .map(|row| {
                        let selected = list.selected == Some(row);
                        let mut item = DropdownItem::new(list.row_label(row))
                            .checked(selected)
                            .on_select(std::rc::Rc::new(move |editor, window, cx| {
                                editor.inspected_vba_form_action(
                                    index,
                                    ControlAction::SelectListRow(row, ListSelectionGesture::Select),
                                    window,
                                    cx,
                                );
                            }));
                        if list.display_columns() != 1 || widths.len() != 1 || control.editing.font.is_some() {
                            let columns = widths
                                .iter()
                                .map(|&(column, width)| {
                                    (
                                        SharedString::from(list.row_cell(row, column).to_owned()),
                                        width,
                                    )
                                })
                                .collect::<Vec<_>>();
                            let font = control.editing.font.clone();
                            item.content = Some(ItemContent::Custom(Rc::new(move || {
                                list_column_row(columns.iter().cloned())
                                    .when_some(font.as_ref(), |row, font| font.caption(row, 4. / 3.))
                                    .into_any_element()
                            })));
                        }
                        item.icon = list
                            .show_option_buttons()
                            .then(|| list_option_icon(selected, false));
                        item
                    }));
                let dropdown = Dropdown::new("vba-form-combo", label, items, &cx.weak_entity())
                    .instance(index)
                    .disabled(disabled || control.editing.locked)
                    .checkmarks(false)
                    .max_visible_rows(list.drop_down_rows() + usize::from(list.visible_headers().is_some()))
                    .when_some(control.editing.font.as_ref(), |dropdown, font| {
                        dropdown.row_height((font.size as f32 / 7500. * 1.4).clamp(22., 1024.))
                            .style_button(|button| font.caption(button, 4. / 3.))
                    })
                    .list_width(ListWidth::Fixed(points(list_width).max(px(1.))))
                    .searchable(false);
                if editable && let Some(input) = form.inputs[index].as_ref() {
                    div()
                        .flex()
                        .size_full()
                        .child(
                            div()
                                .min_w_0()
                                .flex_1()
                                .when(control.editing.match_required, |element| {
                                    element.on_action(cx.listener(
                                        move |editor, _: &InputEscape, window, cx| {
                                            editor.inspected_vba_form_action(
                                                index,
                                                ControlAction::CancelEdit,
                                                window,
                                                cx,
                                            );
                                            cx.stop_propagation();
                                        },
                                    ))
                                })
                                .child(
                                    Input::new(&input.single)
                                        .when_some(control.editing.font.as_ref(), |field, font| font.caption(field, 4. / 3.))
                                        .text_align(control.editing.text_align.rendered())
                                        .disabled(disabled)
                                        .readonly(control.editing.locked)
                                        .aria_label(control.name.clone()),
                                ),
                        )
                        .child(dropdown.button_width(px(button_width)))
                        .into_any_element()
                } else {
                    dropdown.fill_width().into_any_element()
                }
            }
            ControlKind::Page => continue,
            ControlKind::TabStrip | ControlKind::MultiPage => {
                let Some(tabs) = &control.tabs else { continue };
                let vertical = tabs.orientation >= 2;
                let bar = div()
                    .id(("vba-form-tab-bar", index))
                    .flex()
                    .flex_none()
                    .gap_1()
                    .max_w_full()
                    .max_h(points(control.height))
                    .when(vertical, |bar| bar.flex_col())
                    .when(tabs.multi_row, |bar| bar.flex_wrap().overflow_hidden())
                    .when(!tabs.multi_row && vertical, |bar| bar.overflow_y_scroll())
                    .when(!tabs.multi_row && !vertical, |bar| bar.overflow_x_scroll())
                    .children(tabs.items.iter().enumerate().filter_map(|(row, tab)| {
                        if !tab.visible || tabs.style == 2 {
                            return None;
                        }
                        let id = (
                            SharedString::from(format!("vba-form-tab-{index}")),
                            tab.id as usize,
                        );
                        let button = if tabs.selected == row as i32 {
                            primary_button(id)
                        } else {
                            action_button(id)
                        };
                        let button = if let Some(range) =
                            tab_accelerator_range(&tab.caption, &tab.accelerator)
                        {
                            button.accessibility_label(tab.caption.clone()).child(
                                StyledText::new(tab.caption.clone())
                                    .with_highlights([(range, accelerator_highlight())]),
                            )
                        } else {
                            button.label(tab.caption.clone())
                        };
                        let bounds = pointer.track(index, Some(row as i32));
                        Some(
                            div()
                                .id((
                                    SharedString::from(format!("vba-form-tab-tip-{index}")),
                                    tab.id as usize,
                                ))
                                .on_prepaint(move |rect, window, _| {
                                    bounds.set(Some((
                                        rect.origin,
                                        rect.intersect(&window.content_mask().bounds),
                                    )));
                                })
                                .when(!tab.tooltip.is_empty(), |element| {
                                    let tooltip = tab.tooltip.clone();
                                    element.tooltip(move |window, cx| {
                                        gpui_kit::component::tooltip::Tooltip::new(tooltip.clone())
                                            .build(window, cx)
                                    })
                                })
                                .child(
                                    button
                                        .when_some(control.editing.font.as_ref(), |button, font| font.caption(button, 4. / 3.))
                                        .when(tabs.fixed_width > 0., |button| {
                                            button.w(points(tabs.fixed_width))
                                        })
                                        .when(tabs.fixed_height > 0., |button| {
                                            button.h(points(tabs.fixed_height))
                                        })
                                        .when(tabs.style == 0, |button| button.rounded_sm())
                                        .disabled(disabled || !tab.enabled)
                                        .on_click(cx.listener(move |editor, _, window, cx| {
                                            editor.inspected_vba_form_action(
                                                index,
                                                ControlAction::SelectTab { row, focus: false },
                                                window,
                                                cx,
                                            );
                                        })),
                                ),
                        )
                    }));
                let body = (control.kind == ControlKind::MultiPage).then(|| {
                    let page_bounds = pointer.track(index, Some(tabs.selected));
                    let surface = div()
                        .relative()
                        .on_prepaint(move |rect, window, _| {
                            page_bounds.set(Some((
                                rect.origin,
                                rect.intersect(&window.content_mask().bounds),
                            )));
                        })
                        .flex_1()
                        .min_h_0()
                        .min_w_0()
                        .overflow_hidden();
                    if let Some(page) = tabs
                        .items
                        .get(tabs.selected as usize)
                        .filter(|tab| tab.visible)
                        .and_then(|tab| tab.page)
                    {
                        render_form_page(form, index, page, surface, pointer, cx)
                    } else {
                        surface
                    }
                });
                let surface = div()
                    .size_full()
                    .flex()
                    .when(!vertical, |surface| surface.flex_col());
                if matches!(tabs.orientation, 1 | 3) {
                    surface
                        .child(body.unwrap_or_else(|| div().flex_1()))
                        .child(bar)
                        .into_any_element()
                } else {
                    surface.child(bar).children(body).into_any_element()
                }
            }
            ControlKind::CheckBox => h_flex().child(crate::shell::chrome::checkbox_button_a11y(
                ("vba-form-checkbox", index), control.name.clone(),
                &control.selected().map_or(Shown::Mixed, Shown::One), disabled,
                cx.listener(move |editor, _, window, cx| {
                    editor.inspected_vba_form_action(index, ControlAction::Click, window, cx);
                })))
                .child(div().min_w_0()
                    .when_some(control.editing.font.as_ref(), |label, font| font.caption(label, 4. / 3.))
                    .child(caption_content(control)))
                .into_any_element(),
            ControlKind::OptionButton => Radio::new(("vba-form-option", index))
                .map(|radio| match control.editing.font.as_ref() {
                    Some(font) => radio.child(font.caption(div().min_w_0(), 4. / 3.).child(caption_content(control))),
                    None => radio.child(caption_content(control)),
                })
                .accessibility_label(control.name.clone())
                .checked(control.selected() == Some(true))
                .disabled(disabled)
                .on_click(cx.listener(move |editor, _, window, cx| {
                    editor.inspected_vba_form_action(index, ControlAction::Click, window, cx);
                }))
                .into_any_element(),
            ControlKind::ToggleButton => {
                let id = ("vba-form-toggle", index);
                let selected = control.selected();
                let button = if selected == Some(true) {
                    primary_button(id)
                } else {
                    action_button(id)
                };
                button
                    .accessibility_label(control.caption.clone())
                    .child(
                        div().overflow_hidden()
                            .when_some(control.editing.font.as_ref(), |label, font| font.caption(label, 4. / 3.))
                            .child(caption_content(control)),
                    )
                    .when(selected.is_none(), |button| button.bg(rgb(0xd6dce5)))
                    .disabled(disabled)
                    .w_full()
                    .h_full()
                    .on_click(cx.listener(move |editor, _, window, cx| {
                        editor.inspected_vba_form_action(index, ControlAction::Click, window, cx);
                    }))
                    .into_any_element()
            }
            ControlKind::Numeric(settings) => {
                let horizontal = settings.orientation == 1
                    || (settings.orientation == -1 && control.width > control.height);
                let current = control.numeric_value();
                let mut row = div().flex().size_full();
                if !horizontal {
                    row = row.flex_col();
                }
                let arrows = if horizontal {
                    ("◀", "▶")
                } else {
                    ("▼", "▲")
                };
                let actions = if horizontal {
                    [false, true]
                } else {
                    [true, false]
                };
                for (position, forward) in actions.into_iter().enumerate() {
                    if position == 1 && settings.large_change.is_some() {
                        if let Some(slider) = form.scrollbars.get(index).and_then(Option::as_ref) {
                            let slider = Slider::new(slider)
                                .disabled(disabled || settings.min == settings.max)
                                .min_w_0()
                                .min_h_0()
                                .size_full();
                            row = row.child(if horizontal {
                                slider.horizontal()
                            } else {
                                slider.vertical()
                            });
                        }
                    }
                    let instance = form.instance;
                    let step_button = |page, label, amount| {
                        let pointer = Rc::clone(pointer);
                        div()
                            .flex_1()
                            .min_w_0()
                            .min_h_0()
                            .capture_any_mouse_down(cx.listener(
                                move |editor, event: &MouseDownEvent, window, cx| {
                                    if event.button == MouseButton::Left
                                        && pointer
                                            .target(event.position)
                                            .and_then(|target| target.control)
                                            == Some(index)
                                    {
                                        editor.start_inspected_vba_step(
                                            instance, index, forward, page, window, cx,
                                        );
                                    }
                                },
                            ))
                            .child(
                                action_button((
                                    "vba-form-step",
                                    index * 4 + position * 2 + usize::from(page),
                                ))
                                .label(label)
                                .disabled(
                                    disabled
                                        || settings.offset(current, amount, forward) == current,
                                )
                                .w_full()
                                .h_full()
                                .on_click(cx.listener(
                                    move |editor, event, window, cx| {
                                        if !matches!(event, ClickEvent::Mouse(_)) {
                                            editor.inspected_vba_form_action(
                                                index,
                                                ControlAction::Step { forward, page },
                                                window,
                                                cx,
                                            );
                                        }
                                    },
                                )),
                            )
                    };
                    let arrow = if forward { arrows.1 } else { arrows.0 };
                    if let Some(amount) = settings.large_change
                        && position == 1
                    {
                        row = row.child(step_button(true, if forward { "+" } else { "−" }, amount));
                    }
                    row = row.child(step_button(false, arrow, settings.small_change));
                    if let Some(amount) = settings.large_change
                        && position == 0
                    {
                        row = row.child(step_button(true, if forward { "+" } else { "−" }, amount));
                    }
                }
                row.into_any_element()
            }
        };
        surface = surface.child(
            div()
                .id(("vba-form-control", index))
                .on_prepaint(move |rect, window, _| {
                    bounds.set(Some((
                        rect.origin,
                        rect.intersect(&window.content_mask().bounds),
                    )));
                })
                .when_some(
                    form.control_focus.get(index).and_then(Option::as_ref),
                    |element, focus| element.track_focus(focus),
                )
                .when_some(
                    selection_keys(control),
                    |element, keys| {
                        element
                            .capture_key_down(cx.listener(
                                move |editor, event: &KeyDownEvent, window, cx| {
                                    let Some(action) = keys.action(&event.keystroke) else {
                                        return;
                                    };
                                    let returned = editor.inspected_vba_form_key(
                                        index, &event.keystroke, false, window, cx,
                                    );
                                    match (returned, action) {
                                        (KeyAction::Continue, action) => {
                                            editor.inspected_vba_form_action(index, action, window, cx);
                                        }
                                        (KeyAction::Insert(character), action) if character.len_utf16() == 1 => {
                                            if let Some(action) = action.after_list_press(character as u16 as i16) {
                                                editor.inspected_vba_form_action(index, action, window, cx);
                                            }
                                        }
                                        _ => {}
                                    }
                                    window.prevent_default();
                                    cx.stop_propagation();
                                },
                            ))
                            .on_key_up(cx.listener(
                                move |editor, event: &KeyUpEvent, window, cx| {
                                    if keys.action(&event.keystroke).is_some() {
                                        editor.inspected_vba_form_key(
                                            index,
                                            &event.keystroke,
                                            true,
                                            window,
                                            cx,
                                        );
                                    }
                                },
                            ))
                    },
                )
                .when_some(
                    form.inputs
                        .get(index)
                        .and_then(Option::as_ref)
                        .map(|input| input.active(control.editing.multiline)),
                    |element, input| {
                        element
                            .capture_key_down(cx.listener(
                                move |editor, event: &KeyDownEvent, window, cx| {
                                    let action = editor.inspected_vba_form_key(
                                        index,
                                        &event.keystroke,
                                        false,
                                        window,
                                        cx,
                                    );
                                    if action != KeyAction::Continue {
                                        window.prevent_default();
                                        cx.stop_propagation();
                                    }
                                    if let KeyAction::Insert(character) = action {
                                        replace_form_input(&input, character, window, cx);
                                    }
                                },
                            ))
                            .on_key_up(cx.listener(
                                move |editor, event: &KeyUpEvent, window, cx| {
                                    editor.inspected_vba_form_key(
                                        index,
                                        &event.keystroke,
                                        true,
                                        window,
                                        cx,
                                    );
                                },
                            ))
                    },
                )
                .absolute()
                .top(points(control.top - scroll_y))
                .left(points(control.left - scroll_x))
                .w(points(control.width.max(0.)))
                .h(points(control.height.max(0.)))
                .when(!control.tooltip.is_empty(), |element| {
                    let tooltip = control.tooltip.clone();
                    element.tooltip(move |window, cx| {
                        gpui_kit::component::tooltip::Tooltip::new(tooltip.clone())
                            .build(window, cx)
                    })
                })
                .child(child),
        );
    }
    for (axis, limit) in viewport.limits(size).into_iter().enumerate() {
        let flag = 1 << axis;
        if viewport.bars & flag == 0 || limit == 0. && viewport.keep_visible & flag == 0 {
            continue;
        }
        let horizontal = axis == 0;
        let thumb = if size[axis] > 0. { (size[axis] / (size[axis] + limit)).max(0.08) } else { 1. };
        let start = if limit > 0. { (offset[axis] / limit) * (1. - thumb) } else { 0. };
        let theme = cx.theme();
        let track_bounds = Rc::new(Cell::<Option<Bounds<Pixels>>>::new(None));
        let enabled = limit > 0. && parent.is_none_or(|index| form.model.control_enabled(index));
        let key = (form.instance, parent, axis);
        let thumb_element = div().absolute().rounded_sm().bg(theme.border)
            .when(horizontal, |thumb_view| thumb_view.left(relative(start as f32)).w(relative(thumb as f32)).h_full())
            .when(!horizontal, |thumb_view| thumb_view.top(relative(start as f32)).h(relative(thumb as f32)).w_full())
            .id(("vba-form-scroll-thumb", parent.map_or(0, |index| index + 1) * 2 + axis))
            .when(enabled, |element| element.on_drag(
                ViewportThumbDrag { key, grip: Cell::new(px(0.)) },
                move |drag, grip, _, cx| {
                    drag.grip.set(if horizontal { grip.x } else { grip.y });
                    cx.new(|_| ViewportThumbDragView)
                },
            ));
        surface = surface.child(div()
            .id(("vba-form-scroll-track", parent.map_or(0, |index| index + 1) * 2 + axis))
            .absolute().right_0().bottom_0()
            .when(horizontal, |track| track.left_0().h(px(9.)))
            .when(!horizontal, |track| track.top_0().w(px(9.)))
            .bg(theme.muted)
            .on_prepaint({
                let bounds = track_bounds.clone();
                move |rect, _, _| bounds.set(Some(rect))
            })
            .when(enabled, |track| {
                track.on_mouse_down(MouseButton::Left, cx.listener(move |editor, event: &MouseDownEvent, window, cx| {
                    let Some(bounds) = track_bounds.get() else { return };
                    let (position, length) = track_position(bounds, event.position, horizontal);
                    if length <= px(0.) {
                        return;
                    }
                    let fraction = f64::from(position / length);
                    let delta = if fraction < start {
                        -size[axis]
                    } else if fraction > start + thumb {
                        size[axis]
                    } else {
                        return;
                    };
                    let mut motion = [0.; 2];
                    motion[axis] = delta;
                    let mut actions = [0; 2];
                    actions[axis] = if delta < 0. { 3 } else { 4 };
                    editor.inspected_viewport_action(
                        ModalFormAction::ScrollViewport { parent, actions, delta: motion }, window, cx,
                    );
                    cx.stop_propagation();
                }))
                .on_drag_move(cx.listener(move |editor, event: &DragMoveEvent<ViewportThumbDrag>, window, cx| {
                    let drag = event.drag(cx);
                    if drag.key != key {
                        return;
                    }
                    let (position, length) = track_position(event.bounds, event.event.position, horizontal);
                    let Some(fraction) = thumb_fraction(position, length, drag.grip.get(), thumb) else { return };
                    editor.inspected_viewport_action(
                        ModalFormAction::PositionViewport { parent, axis, fraction }, window, cx,
                    );
                    cx.stop_propagation();
                }))
            })
            .child(thumb_element));
    }
    surface
}

struct ViewportThumbDrag {
    key: (Option<u64>, Option<usize>, usize),
    grip: Cell<Pixels>,
}

struct ViewportThumbDragView;

impl Render for ViewportThumbDragView {
    fn render(&mut self, _: &mut Window, _: &mut Context<Self>) -> impl IntoElement {
        div()
    }
}

fn track_position(bounds: Bounds<Pixels>, position: Point<Pixels>, horizontal: bool) -> (Pixels, Pixels) {
    if horizontal {
        (position.x - bounds.left(), bounds.size.width)
    } else {
        (position.y - bounds.top(), bounds.size.height)
    }
}

fn thumb_fraction(position: Pixels, length: Pixels, grip: Pixels, thumb: f64) -> Option<f64> {
    if length <= px(0.) || thumb >= 1. {
        return None;
    }
    let travel = f64::from(length) * (1. - thumb);
    Some((f64::from(position - grip) / travel).clamp(0., 1.))
}

fn pointer_surface(
    model: &RuntimeForm,
    pointer: &Rc<PointerLayout>,
    handler: fn(
        &mut BaseEditor,
        PointerPhase,
        PointerInput,
        Option<PointerTarget>,
        &mut Window,
        &mut Context<BaseEditor>,
    ),
    cx: &mut Context<BaseEditor>,
) -> Div {
    let handle_move = cx.listener({
        let pointer = Rc::clone(pointer);
        move |editor, event: &MouseMoveEvent, window, cx| {
            handler(
                editor,
                PointerPhase::Move,
                PointerInput {
                    position: event.position,
                    modifiers: event.modifiers,
                },
                pointer.target(event.position),
                window,
                cx,
            );
        }
    });
    div()
        .relative()
        .overflow_hidden()
        .w(points(model.width.clamp(60., 720.)))
        .h(points(model.height.clamp(30., 800.)))
        .on_prepaint({
            let pointer = Rc::clone(pointer);
            move |bounds, _, _| pointer.surface.set(Some(bounds))
        })
        .capture_any_mouse_down(cx.listener({
            let pointer = Rc::clone(pointer);
            move |editor, event: &MouseDownEvent, window, cx| {
                if let Some(button) = forms_mouse_button(event.button) {
                    handler(
                        editor,
                        PointerPhase::Down(button),
                        PointerInput {
                            position: event.position,
                            modifiers: event.modifiers,
                        },
                        pointer.target(event.position),
                        window,
                        cx,
                    );
                }
            }
        }))
        .child(
            canvas(|_, _, _| {}, {
                let handle_captured_down = cx.listener({
                    let pointer = Rc::clone(pointer);
                    move |editor, event: &MouseDownEvent, window, cx| {
                        if pointer.target(event.position).is_none()
                            && let Some(button) = forms_mouse_button(event.button)
                        {
                            handler(
                                editor,
                                PointerPhase::Down(button),
                                PointerInput {
                                    position: event.position,
                                    modifiers: event.modifiers,
                                },
                                None,
                                window,
                                cx,
                            );
                        }
                    }
                });
                let handle_up = cx.listener(move |editor, event: &MouseUpEvent, window, cx| {
                    if let Some(button) = forms_mouse_button(event.button) {
                        handler(
                            editor,
                            PointerPhase::Up(button),
                            PointerInput {
                                position: event.position,
                                modifiers: event.modifiers,
                            },
                            None,
                            window,
                            cx,
                        );
                    }
                });
                // Captured buttons continue to receive movement and release outside the form.
                let handle_captured_move =
                    cx.listener(move |editor, event: &MouseMoveEvent, window, cx| {
                        handler(
                            editor,
                            PointerPhase::Move,
                            PointerInput {
                                position: event.position,
                                modifiers: event.modifiers,
                            },
                            None,
                            window,
                            cx,
                        );
                    });
                move |_, _, window, _| {
                    window.on_mouse_event(move |event, phase, window, cx| {
                        if phase == DispatchPhase::Capture {
                            handle_captured_down(event, window, cx);
                        }
                    });
                    window.on_mouse_event(move |event, phase: DispatchPhase, window, cx| {
                        if phase == DispatchPhase::Capture {
                            handle_up(event, window, cx);
                        }
                    });
                    window.on_mouse_event(
                        move |event: &MouseMoveEvent, phase: DispatchPhase, window, cx| {
                            if phase == DispatchPhase::Capture && event.pressed_button.is_some() {
                                handle_captured_move(event, window, cx);
                            }
                        },
                    );
                }
            })
            .absolute()
            .size_full(),
        )
        .on_mouse_move({
            move |event, window, cx| {
                if event.pressed_button.is_none() {
                    handle_move(event, window, cx);
                }
            }
        })
}

pub(super) fn panel(form: &LiveForm, cx: &mut Context<BaseEditor>) -> SidebarPanel {
    let pointer = Rc::new(PointerLayout::default());
    let surface = pointer_surface(&form.model, &pointer, BaseEditor::inspected_vba_form_pointer, cx);
    let body = v_flex()
        .gap_2()
        .capture_key_up(cx.listener(BaseEditor::inspected_vba_form_command_key_up))
        .child(render_controls(&FormView {
            instance: None,
            model: &form.model, inputs: &form.inputs, scrollbars: &form.scrollbars,
            control_focus: &form.control_focus,
        }, None, surface, &pointer, cx))
        .children(crate::shell::chrome::panel_message(&form.message));
    SidebarPanel::with_footer(
        form.model.caption.clone(),
        body.into_any_element(),
        action_bar().action(
            ActionDefinition::new("vba-close-form", "", ActionButtonKind::Normal)
                .label(text("_shell.close"))
                .no_submit()
                .on_click(cx.listener(|editor, _, window, cx| {
                    editor.close_inspected_vba_form(window, cx);
                })),
        ),
    )
    .modal_named("vba_userform")
    .submit_type(SubmitType::None)
}

#[cfg(test)]
mod tests {
    #[test]
    fn vba_form_key_press_round_trips_single_byte_ansi_without_intercepting_ime() {
        for (page, key, code) in [(1252, "é", 233), (1252, "€", 128), (932, "ｱ", 177), (1251, "Я", 223)] {
            assert_eq!(super::encode_form_character(key, page), Some(code));
            assert_eq!(super::decode_form_character(code, page), key.chars().next());
        }
        for key in ["日", "😀", "ab", "", "é"] {
            assert_eq!(super::encode_form_character(key, 932), None);
        }
        for code in [-1, 0, 9, 127, 0x81, 256] {
            assert_eq!(super::decode_form_character(code, 932), None);
        }
    }

    #[test]
    fn vba_form_key_press_maps_control_characters_and_excludes_navigation() {
        let mut key = super::Keystroke { key: String::new(), key_char: Some("x".into()), modifiers: Default::default() };
        key.modifiers.control = true;
        for (name, expected) in [("a", 1), ("Z", 26), ("[", 27), ("\\", 28), ("]", 29), ("^", 30), ("_", 31)] {
            key.key = name.into();
            assert_eq!(super::forms_character(&key), Some(expected));
        }
        key.modifiers.control = false;
        for name in ["tab", "enter", "numpadenter", "left", "right", "up", "down", "delete"] {
            key.key = name.into();
            assert_eq!(super::forms_character(&key), None);
        }
    }

    #[test]
    fn vba_form_key_down_codes_match_vba_keyboard_constants() {
        let mappings = [
            ("shift", "Shift"), ("alt", "Menu"), ("control", "Control"),
            ("pause", "Pause"), ("capslock", "Capital"), ("printscreen", "Snapshot"),
            ("help", "Help"), ("numpad0", "Numpad0"), ("numpad9", "Numpad9"),
            ("numpadadd", "Add"), ("numpadenter", "Return"), ("numlock", "Numlock"),
            ("numpaddecimal", "Decimal"), ("numpaddivide", "Divide"), ("f16", "F16"),
        ];
        let mut code = String::from("Sub Main()\n");
        for (_, name) in mappings {
            code.push_str(&format!("Debug.Print vbKey{name}\n"));
        }
        code.push_str("End Sub");
        let mut document = ibis_doc_model::Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let run = crate::vba_host::run_workbook_macro(&mut document, sheet, &code, "Main", &[]).unwrap();
        assert_eq!(run.immediate_output, mappings.map(|(key, _)| super::forms_key_code(key).unwrap().to_string()));
        for invalid in ["f01", "f+1", "f25", "numpad10", "numpad"] {
            assert_eq!(super::forms_key_code(invalid), None);
        }
    }

    #[test]
    fn enter_field_behavior_selects_or_recalls_text_in_form_widgets() {
        use super::{ControlKind, FormInput, FormFocusSelection, TextEditing, apply_form_input_selection};
        use crate::shell::{app_hooks, editor::BaseEditor, format::{Driver, FormatDriver}};
        use gpui_kit::{AppContext as _, HeadlessAppContext, NoopTextSystem, px, size};
        use gpui_kit::component::input::{InputState, TextareaState};
        use ibis_formats::Kind;

        static DRIVER: Driver<crate::Workbook> = Driver::new();
        static DRIVERS: [(Kind, &dyn FormatDriver); 1] = [(Kind::Workbook, &DRIVER)];
        app_hooks::register(app_hooks::AppHooks { app_init: gpui_kit::component::init, drivers: &DRIVERS });
        let mut app = HeadlessAppContext::new(std::sync::Arc::new(NoopTextSystem));
        app.update(gpui_kit::component::init);
        let home = app.open_window(size(px(900.), px(600.)), |window, cx| {
            cx.new(|cx| BaseEditor::new(ibis_formats::blank(Kind::Workbook), window, cx))
        }).unwrap();
        app.update(|cx| {
            home.update(cx, |_, window, cx| {
                let text = "東😀京";
                let single = cx.new(|cx| {
                    let mut input = InputState::new(window, cx);
                    input.set_value(text, window, cx);
                    input
                });
                let multiline = cx.new(|cx| {
                    let mut input = TextareaState::new(window, cx);
                    input.set_value(text, window, cx);
                    input
                });
                let form = FormInput {
                    single: single.clone(), multiline: Some(multiline.clone()), wraps: std::cell::Cell::new(false),
                };
                let mut editing = TextEditing::default();
                let kind = ControlKind::TextBox;
                let mode = FormFocusSelection::Tab;
                assert!(form.selection_input(ControlKind::RefEdit, &editing, mode).is_none());
                apply_form_input_selection(form.selection_input(kind, &editing, mode), mode, cx);
                assert_eq!(single.read(cx).selected_range(), 0..text.len());

                let emoji = "東".len().."東😀".len();
                single.update(cx, |input, cx| input.set_selected_range(emoji.clone(), cx));
                editing.recall_selection = true;
                apply_form_input_selection(form.selection_input(kind, &editing, mode), mode, cx);
                assert_eq!(single.read(cx).selected_range(), emoji);

                editing.recall_selection = false;
                editing.multiline = true;
                apply_form_input_selection(form.selection_input(kind, &editing, mode), mode, cx);
                assert_eq!(multiline.read(cx).selected_range(), 0..text.len());
                let mode = FormFocusSelection::End;
                apply_form_input_selection(form.selection_input(kind, &editing, mode), mode, cx);
                assert_eq!(multiline.read(cx).selected_range(), text.len()..text.len());
            }).unwrap();
        });
    }

    #[test]
    fn vba_program_form_tab_key_behavior_inserts_only_into_editable_multiline_fields() {
        use super::{ControlKind, Keystroke, ModalFormAction, ModalFormPrompt, Modifiers, RuntimeForm, TextEditing};
        use crate::ext::*;
        use crate::shell::{app_hooks, editor::BaseEditor, format::{Driver, FormatDriver}};
        use crate::vba_host::RuntimeControl;
        use gpui_kit::{AppContext as _, HeadlessAppContext, NoopTextSystem, px, size};
        use ibis_formats::Kind;

        static DRIVER: Driver<crate::Workbook> = Driver::new();
        static DRIVERS: [(Kind, &dyn FormatDriver); 1] = [(Kind::Workbook, &DRIVER)];
        app_hooks::register(app_hooks::AppHooks { app_init: gpui_kit::component::init, drivers: &DRIVERS });
        let mut app = HeadlessAppContext::new(std::sync::Arc::new(NoopTextSystem));
        app.update(gpui_kit::component::init);
        let home = app.open_window(size(px(900.), px(600.)), |window, cx| {
            cx.new(|cx| BaseEditor::new(ibis_formats::blank(Kind::Workbook), window, cx))
        }).unwrap();
        app.update(|cx| {
            home.update(cx, |editor, window, cx| {
                editor.open_vba_inspector(window, cx);
                let controls = [false, true].into_iter().enumerate().map(|(index, locked)| RuntimeControl {
                    state: crate::vba_host::FormControlState::DesignTime,
                    editing: TextEditing { multiline: true, tab_key_behavior: true, locked, ..Default::default() },
                    tab_index: index as i16,
                    tab_stop: true,
                    parent: None,
                    name: format!("Field{index}"),
                    kind: ControlKind::TextBox,
                    caption: String::new(),
                    value: "AB".into(),
                    triple_state: false,
                    group: String::new(),
                    tag: String::new(),
                    tooltip: String::new(),
                    list: None,
                    picture: None,
                    tabs: None,
                    width: 80.,
                    height: 26.,
                    left: 0.,
                    top: index as f64 * 28.,
                    visible: true,
                    enabled: true,
                }).collect();
                let model = RuntimeForm {
                    font: None, tag: String::new(), name: "Probe".into(), caption: "Probe".into(),
                    width: 100., height: 80., controls, close_requested: false,
                    visibility: Default::default(), abrupt_end: false, return_integer: None,
                    focus: Default::default(),
                };
                let form = ModalFormPrompt::new(1, model, None, window, cx);
                let editors = [0, 1].map(|index| form.inputs[index].as_ref().unwrap().multiline.clone().unwrap());
                let targets = [0, 1].map(|index| form.control_focus_at(index, cx).unwrap());
                editor.wb_mut().panels.vba_inspector.as_mut().unwrap().debug_form = Some(form);
                for input in &editors {
                    input.update(cx, |state, cx| state.set_selected_range(1..1, cx));
                }
                let mut tab = Keystroke { key: "tab".into(), key_char: None, modifiers: Modifiers::default() };
                targets[0].focus(window, cx);
                assert!(editor.program_form_command_key(&tab, window, cx));
                assert_eq!(editors[0].read(cx).value().as_str(), "A\tB");
                assert!(targets[0].is_focused(window));
                targets[1].focus(window, cx);
                assert!(editor.program_form_command_key(&tab, window, cx));
                assert_eq!(editors[1].read(cx).value().as_str(), "AB");
                assert!(targets[1].is_focused(window));
                let (response, request) = std::sync::mpsc::channel();
                editor.wb_mut().panels.vba_inspector.as_mut().unwrap().debug_form.as_mut().unwrap().response = Some(response);
                tab.modifiers.shift = true;
                assert!(editor.program_form_command_key(&tab, window, cx));
                assert!(targets[1].is_focused(window));
                assert!(matches!(request.try_recv(), Ok(ModalFormAction::TabKey { focused: Some(1), shift: 1 })));

                let (response, initial) = std::sync::mpsc::channel();
                let form = editor.wb_mut().panels.vba_inspector.as_mut().unwrap().debug_form.as_mut().unwrap();
                form.response = Some(response);
                targets[0].focus(window, cx);
                editors[0].update(cx, |state, cx| state.set_selected_range(1..1, cx));
                let key = |letter: &str| Keystroke { key: letter.into(), key_char: Some(letter.into()), modifiers: Modifiers::default() };
                assert!(editor.program_form_key_down(&key("a"), window, cx));
                assert!(editor.program_form_key_down(&key("b"), window, cx));
                let ModalFormAction::TextKey(first) = initial.try_recv().unwrap() else { panic!("expected first printable key") };
                assert_eq!((first.code, first.previous.as_str(), first.selection), (97, "A\tB", 1..1));
                assert!(initial.try_recv().is_err());
                let (response, next) = std::sync::mpsc::channel();
                let form = editor.wb_mut().panels.vba_inspector.as_mut().unwrap().debug_form.as_mut().unwrap();
                let mut model = form.model.clone();
                model.controls[0].value = "AZ\tB".into();
                model.request_control_edit_range(0, 2..2);
                form.refresh(model, Some(response), window, cx);
                let ModalFormAction::TextKey(second) = next.try_recv().unwrap() else { panic!("expected queued printable key") };
                assert_eq!((second.code, second.previous.as_str(), second.selection), (98, "AZ\tB", 2..2));
                form.enter_release_target = Some(0);
                form.respond(ModalFormAction::TabKey { focused: Some(0), shift: 0 });
                form.respond(ModalFormAction::Close);
                let (response, next) = std::sync::mpsc::channel();
                let mut replacement = form.model.clone();
                replacement.controls[0].name = "NewTextBox".into();
                form.refresh(replacement, Some(response), window, cx);
                assert!(form.enter_release_target.is_none());
                assert!(matches!(next.try_recv(), Ok(ModalFormAction::Close)));
                assert!(form.pending.is_empty());
            }).unwrap();
        });
    }

    #[test]
    fn vba_modeless_windows_route_close_to_their_own_form_instance() {
        use crate::ext::*;
        use crate::shell::{app_hooks, editor::BaseEditor, format::{Driver, FormatDriver}};
        use gpui_kit::{AppContext, size};
        use ibis_formats::Kind;
        use std::sync::Arc;

        static WORKBOOK: Driver<crate::Workbook> = Driver::new();
        static DRIVERS: [(Kind, &dyn FormatDriver); 1] = [(Kind::Workbook, &WORKBOOK)];
        app_hooks::register(app_hooks::AppHooks {
            app_init: gpui_kit::component::init,
            drivers: &DRIVERS,
        });
        let code = r#"
Private first As UserForm1
Private second As UserForm1
Sub Main()
    Set first = New UserForm1
    first.Caption = "First"
    Dim list As Object
    Range("A1").Value2 = "old value"
    Set list = first.Controls.Add("Forms.ListBox.1", "ListBox1")
    list.RowSource = "A1:A1"
    Dim input As Object
    Set input = first.Controls.Add("Forms.TextBox.1", "MaskedEntry")
    input.PasswordChar = "*"
    input.Text = "fixture"
    Dim combo As Object
    Set combo = first.Controls.Add("Forms.ComboBox.1", "ChoiceEdit")
    combo.AddItem "Original"
    combo.AddItem "Accepted"
    combo.MatchEntry = 1
    combo.ListIndex = 0
    Dim accept As Object
    Set accept = first.Controls.Add("Forms.CommandButton.1", "AcceptButton")
    accept.Default = True
    Dim dismiss As Object
    Set dismiss = first.Controls.Add("Forms.CommandButton.1", "DismissButton")
    dismiss.Cancel = True
    Dim inputCombo As Object
    Set inputCombo = first.Controls.Add("Forms.ComboBox.1", "InputCombo")
    inputCombo.Text = "AB"
    Dim counter As Object
    Set counter = first.Controls.Add("Forms.SpinButton.1", "Counter")
    counter.SmallChange = 3
    Debug.Print input.PasswordChar, input.Text
    first.Show vbModeless
    Set second = New UserForm1
    second.Caption = "Second"
    Dim other As Object
    Set other = second.Controls.Add("Forms.TextBox.1", "OtherField")
    second.Show vbModeless
End Sub
"#;
        let mut app = gpui_kit::HeadlessAppContext::new(Arc::new(gpui_kit::NoopTextSystem));
        app.update(gpui_kit::component::init);
        let home = app.open_window(size(px(960.), px(600.)), |window, cx| {
            cx.new(|cx| BaseEditor::new(ibis_formats::blank(Kind::Workbook), window, cx))
        }).unwrap();
        let project = super::super::writer::create_workbook_project(code, "ThisWorkbook", &[])
            .and_then(super::super::writer::append_blank_form)
            .unwrap();
        let mut modules = super::super::inspect_project(project).unwrap();
        let form = modules.iter_mut().find(|module| module.kind == super::super::ModuleKind::Form).unwrap();
        form.draft = Some(r#"
Private hadClose As Boolean
Private hadExit As Boolean
Private exitArgument As Object
Private keyArgument As Object
Private comboBackspaces As Integer
Private Sub UserForm_Activate()
    Range("AA1").Value2 = Range("AA1").Value2 & Me.Caption & ";"
End Sub
Private Sub UserForm_Deactivate()
    Range("AB1").Value2 = Range("AB1").Value2 & Me.Caption & ";"
End Sub
Private Sub AcceptButton_Click()
    Range("G1").Value2 = Range("G1").Value2 & "Click;"
    If Not keyArgument Is Nothing Then
        On Error Resume Next
        Dim code As Integer
        code = keyArgument.Value
        Range("H1").Value2 = Err.Number
    End If
End Sub
Private Sub AcceptButton_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Range("G1").Value2 = Range("G1").Value2 & KeyCode.Value & ":" & Shift & ";"
    KeyCode.Value = 0
    Set keyArgument = KeyCode
End Sub
Private Sub DismissButton_Click()
    Range("K1").Value2 = "Cancel"
End Sub
Private Sub ListBox1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii.Value = 110 Then KeyAscii.Value = 0
    If KeyAscii.Value = 120 Then KeyAscii.Value = 110
End Sub
Private Sub ListBox1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Range("I1").Value2 = Range("I1").Value2 & KeyCode.Value & ":" & Shift & ";"
End Sub
Private Sub OtherField_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Range("J2").Value2 = Me.Caption & ":" & KeyCode.Value & ":" & Shift
    Me.Controls("OtherField").Enabled = False
End Sub
Private Sub UserForm_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Range("J1").Value2 = Me.Caption & ":" & KeyCode.Value & ":" & Shift
End Sub
Private Sub MaskedEntry_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    Range("L1").Value2 = Range("L1").Value2 & KeyAscii.Value & ";"
    If KeyAscii.Value = 24 Then KeyAscii.Value = 0
    If KeyAscii.Value = 120 Then KeyAscii.Value = 0
    If KeyAscii.Value = 97 Then KeyAscii.Value = 90
    If KeyAscii.Value = 101 Then Err.Raise 5
End Sub
Private Sub MaskedEntry_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As MSForms.fmShiftState)
    If KeyCode.Value = 9 Or KeyCode.Value = 66 Then
        Range("M1").Value2 = Range("M1").Value2 & KeyCode.Value & ":" & Shift & ";"
        If Shift = 0 Then KeyCode.Value = 0
    End If
End Sub
Private Sub InputCombo_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    Range("N1").Value2 = Range("N1").Value2 & KeyAscii.Value & ";"
    If KeyAscii.Value = 120 Then KeyAscii.Value = 0
    If KeyAscii.Value = 97 Then KeyAscii.Value = 89
    If KeyAscii.Value = 8 Then
        comboBackspaces = comboBackspaces + 1
        If comboBackspaces = 1 Then KeyAscii.Value = 0
        If comboBackspaces = 2 Then KeyAscii.Value = 90
    End If
    If KeyAscii.Value = 98 Then KeyAscii.Value = 8
End Sub
Private Sub MaskedEntry_Enter()
    Range("C1").Value2 = Range("C1").Value2 + 1
    Range("D1").Value2 = Range("D1").Value2 & "Text Enter;"
    If Not exitArgument Is Nothing Then
        On Error Resume Next
        Dim canceled As Boolean
        canceled = exitArgument.Value
        Range("E1").Value2 = Err.Number
    End If
End Sub
Private Sub MaskedEntry_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    Range("D2").Value2 = Range("D2").Value2 & "Before;"
    If Me.Controls("MaskedEntry").Text = "reject" Then Cancel = True
End Sub
Private Sub MaskedEntry_AfterUpdate()
    Range("D2").Value2 = Range("D2").Value2 & "After;"
End Sub
Private Sub MaskedEntry_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    Range("D1").Value2 = Range("D1").Value2 & "Text Exit;"
    Set exitArgument = Cancel
    If Not hadExit Then
        hadExit = True
        Cancel = True
    End If
End Sub
Private Sub ChoiceEdit_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    Range("D3").Value2 = Range("D3").Value2 & "Before;"
    If Me.Controls("ChoiceEdit").Text = "reject" Then Cancel = True
End Sub
Private Sub ChoiceEdit_AfterUpdate()
    Range("D3").Value2 = Range("D3").Value2 & "After;"
    Me.Controls("ChoiceEdit").MatchRequired = True
End Sub
Private Sub ChoiceEdit_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    Range("D3").Value2 = Range("D3").Value2 & "Exit;"
End Sub
Private Sub ListBox1_Enter()
    Range("D1").Value2 = Range("D1").Value2 & "List Enter;"
End Sub
Private Sub ListBox1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    Range("D1").Value2 = Range("D1").Value2 & "List Exit;"
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If Me.Caption = "First" And Not hadClose Then
        hadClose = True
        Cancel = True
    End If
End Sub
"#.into());
        let entry = modules.iter().position(|module| module.kind == super::super::ModuleKind::Standard).unwrap();
        let mut runner = super::super::compile_workbook_module(&modules, entry, &[]).unwrap();
        app.update(|cx| {
            home.update(cx, |editor, window, cx| {
                editor.open_vba_inspector(window, cx);
                runner.allow_modeless_forms(true);
                let active_slide = editor.current_slide;
                let result = runner.invoke(&mut editor.document, active_slide, "Main", &[]).unwrap();
                assert_eq!(result.immediate_output, ["*\tfixture"]);
                runner.allow_modeless_forms(false);
                editor.wb_mut().panels.vba_inspector.as_mut().unwrap().loaded = Some((entry, runner, Default::default()));
                editor.refresh_modeless_vba_forms(window, cx);
            }).unwrap();
        });
        app.run_until_parked();

        let forms = app.update(|cx| {
            let editor = home.entity(cx).unwrap();
            let inspector = editor.read(cx).wb().panels.vba_inspector.as_ref().unwrap();
            let sheet = ibis_doc_model::sheet_calc::sheet_of_slide(&editor.read(cx).document.presentation().slides[0]).unwrap();
            let trace = &sheet.cell(0, 26).unwrap().text;
            assert!(matches!(trace.as_str(), "First;Second;" | "Second;First;"), "{trace}");
            let deactivated = &sheet.cell(0, 27).unwrap().text;
            assert_eq!(deactivated, &format!("{};", trace.split(';').next().unwrap()));
            assert!(inspector.inline_modeless_form().is_none());
            inspector.modeless_forms.iter().map(|(&id, form)| {
                (id, form.native_window.unwrap(), form.model.caption.clone())
            }).collect::<Vec<_>>()
        });
        assert_eq!(forms.len(), 2);
        assert_eq!((&*forms[0].2, &*forms[1].2), ("First", "Second"));
        app.update(|cx| {
            home.update(cx, |editor, window, cx| {
                let active_slide = editor.current_slide;
                crate::vba_host::run_workbook_macro(
                    &mut editor.document, active_slide,
                    "Sub EditCell()\nRange(\"A1\").Value2 = \"new value\"\nEnd Sub",
                    "EditCell", &[],
                ).unwrap();
                editor.sync_modeless_control_sources(window, cx);
            }).unwrap();
        });
        app.run_until_parked();
        app.update(|cx| {
            let editor = home.entity(cx).unwrap();
            let panel = editor.read(cx).wb().panels.vba_inspector.as_ref().unwrap();
            let first = &panel.modeless_forms[&forms[0].0];
            let list = first.model.controls[0].list.as_ref().unwrap();
            assert_eq!(list.row_cell(0, 0), "new value");
            let input = first.inputs[1].as_ref().unwrap();
            assert!(input.single.read(cx).presentation().is_masked());
            assert!(input.multiline.as_ref().unwrap().read(cx).presentation().is_masked());
            assert_eq!(input.single.read(cx).value().as_str(), "fixture");
            assert!(first.row_source_problem.is_none());
        });
        let (first, handle, _) = &forms[0];
        app.update_window(*handle, |_, window, cx| {
            let editor = home.entity(cx).unwrap();
            editor.update(cx, |editor, cx| {
                editor.start_inspected_vba_step(Some(forms[1].0), 6, true, false, window, cx);
                editor.start_inspected_vba_step(Some(*first), 6, true, false, window, cx);
                let panel = editor.wb_mut().panels.vba_inspector.as_mut().unwrap();
                let form = panel.modeless_forms.get_mut(first).unwrap();
                assert_eq!(form.model.controls[6].numeric_value(), 3);
                assert!(form.step_repeat.is_some());
                form.pointer_action(
                    super::PointerPhase::Up(1),
                    super::PointerInput { position: Default::default(), modifiers: Default::default() },
                    None,
                );
                assert!(form.step_repeat.is_none());
            });
        }).unwrap();
        app.update_window(*handle, |_, window, cx| {
            crate::shell::front::focus_tool_window(window);
            window.draw(cx).clear(cx);
        }).unwrap();
        app.run_until_parked();
        for (step, target) in [1, 1, 0, 0, 1].into_iter().enumerate() {
            app.update_window(*handle, |_, window, cx| {
                let editor = home.entity(cx).unwrap();
                let panel = editor.read(cx).wb().panels.vba_inspector.as_ref().unwrap();
                let target = panel.modeless_forms[first].control_focus_at(target, cx).unwrap();
                target.focus(window, cx);
            }).unwrap();
            app.run_until_parked();
            if step == 2 {
                app.update_window(*handle, |_, window, cx| {
                    let editor = home.entity(cx).unwrap();
                    let panel = editor.read(cx).wb().panels.vba_inspector.as_ref().unwrap();
                    let text = panel.modeless_forms[first].control_focus_at(1, cx).unwrap();
                    assert!(text.is_focused(window));
                }).unwrap();
            }
        }
        app.update(|cx| {
            let editor = home.entity(cx).unwrap();
            let (_, sheet) = editor.read(cx).current_sheet().unwrap();
            assert_eq!(sheet.cell(0, 2).unwrap().value, ibis_doc_model::CellValue::Number(2.));
            assert_eq!(sheet.cell(0, 3).unwrap().value, ibis_doc_model::CellValue::Text(
                "Text Enter;Text Exit;Text Exit;List Enter;List Exit;Text Enter;".into()
            ));
            assert_eq!(sheet.cell(0, 4).unwrap().value, ibis_doc_model::CellValue::Number(91.));
        });
        for (text, expected, focused) in [
            ("reject", "fixture", 1),
            ("accept", "accept", 0),
        ] {
            app.update_window(*handle, |_, window, cx| {
                let editor = home.entity(cx).unwrap();
                editor.update(cx, |editor, cx| {
                    editor.modeless_vba_form_action(
                        *first, super::ModalFormAction::Control(1, ControlAction::Text(text.into())), window, cx,
                    );
                });
            }).unwrap();
            app.run_until_parked();
            app.update_window(*handle, |_, window, cx| {
                window.draw(cx).clear(cx);
                let editor = home.entity(cx).unwrap();
                let panel = editor.read(cx).wb().panels.vba_inspector.as_ref().unwrap();
                panel.modeless_forms[first].control_focus_at(0, cx).unwrap().focus(window, cx);
            }).unwrap();
            app.run_until_parked();
            app.update_window(*handle, |_, window, cx| {
                let editor = home.entity(cx).unwrap();
                let panel = editor.read(cx).wb().panels.vba_inspector.as_ref().unwrap();
                let form = &panel.modeless_forms[first];
                assert_eq!(form.model.controls[1].value, expected, "after edit {text}");
                assert!(form.control_focus_at(focused, cx).unwrap().is_focused(window), "after edit {text}");
            }).unwrap();
        }
        app.update(|cx| {
            let editor = home.entity(cx).unwrap();
            let (_, sheet) = editor.read(cx).current_sheet().unwrap();
            assert_eq!(sheet.cell(1, 3).unwrap().value, CellValue::Text("Before;Before;After;".into()));
            assert_eq!(sheet.cell(0, 3).unwrap().value, CellValue::Text(
                "Text Enter;Text Exit;Text Exit;List Enter;List Exit;Text Enter;Text Exit;List Enter;".into()
            ));
        });
        for (step, (target, edit)) in [(2, Some("reject")), (0, None), (2, Some("Ac")), (0, None)].into_iter().enumerate() {
            app.update_window(*handle, |_, window, cx| {
                window.draw(cx).clear(cx);
                let editor = home.entity(cx).unwrap();
                let panel = editor.read(cx).wb().panels.vba_inspector.as_ref().unwrap();
                panel.modeless_forms[first].control_focus_at(target, cx).unwrap().focus(window, cx);
            }).unwrap();
            app.run_until_parked();
            if let Some(edit) = edit {
                app.update_window(*handle, |_, window, cx| {
                    let editor = home.entity(cx).unwrap();
                    editor.update(cx, |editor, cx| {
                        editor.modeless_vba_form_action(
                            *first, super::ModalFormAction::Control(2, ControlAction::Text(edit.into())), window, cx,
                        );
                    });
                }).unwrap();
                app.run_until_parked();
            }
            if step == 1 {
                app.update_window(*handle, |_, window, cx| {
                    let editor = home.entity(cx).unwrap();
                    let panel = editor.read(cx).wb().panels.vba_inspector.as_ref().unwrap();
                    let form = &panel.modeless_forms[first];
                    let list = form.model.controls[2].list.as_ref().unwrap();
                    assert!(form.control_focus_at(2, cx).unwrap().is_focused(window));
                    assert_eq!((list.selected, list.text().as_ref()), (Some(0), "Original"));
                }).unwrap();
            }
        }
        app.update(|cx| {
            let editor = home.entity(cx).unwrap();
            let editor = editor.read(cx);
            let (_, sheet) = editor.current_sheet().unwrap();
            let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
            let list = panel.modeless_forms[first].model.controls[2].list.as_ref().unwrap();
            assert_eq!((list.selected, list.text().as_ref()), (Some(1), "Accepted"));
            assert_eq!(sheet.cell(2, 3).unwrap().value, CellValue::Text("Before;Before;After;Exit;".into()));
        });
        for (target, action) in [
            (2, Some(ControlAction::Text("miss".into()))),
            (0, Some(ControlAction::CancelEdit)),
            (0, None),
        ] {
            app.update_window(*handle, |_, window, cx| {
                window.draw(cx).clear(cx);
                let editor = home.entity(cx).unwrap();
                let panel = editor.read(cx).wb().panels.vba_inspector.as_ref().unwrap();
                panel.modeless_forms[first].control_focus_at(target, cx).unwrap().focus(window, cx);
            }).unwrap();
            app.run_until_parked();
            if let Some(action) = action {
                app.update_window(*handle, |_, window, cx| {
                    let editor = home.entity(cx).unwrap();
                    editor.update(cx, |editor, cx| {
                        if matches!(action, ControlAction::CancelEdit) {
                            let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
                            let form = &panel.modeless_forms[first];
                            let list = form.model.controls[2].list.as_ref().unwrap();
                            assert_eq!((list.selected, list.text().as_ref()), (None, "miss"));
                            assert!(form.control_focus_at(2, cx).unwrap().is_focused(window));
                        }
                        editor.modeless_vba_form_action(
                            *first, super::ModalFormAction::Control(2, action), window, cx,
                        );
                    });
                }).unwrap();
                app.run_until_parked();
            }
        }
        app.update_window(*handle, |_, window, cx| {
            let editor = home.entity(cx).unwrap();
            let editor = editor.read(cx);
            let (_, sheet) = editor.current_sheet().unwrap();
            let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
            let form = &panel.modeless_forms[first];
            let list = form.model.controls[2].list.as_ref().unwrap();
            assert_eq!((list.selected, list.text().as_ref()), (Some(1), "Accepted"));
            assert!(form.control_focus_at(0, cx).unwrap().is_focused(window));
            assert_eq!(sheet.cell(2, 3).unwrap().value, CellValue::Text("Before;Before;After;Exit;Exit;".into()));
        }).unwrap();
        app.update_window(*handle, |_, window, cx| {
            let editor = home.entity(cx).unwrap();
            editor.update(cx, |editor, cx| {
                for (letter, expected) in [("n", None), ("x", Some(0))] {
                    let key = super::Keystroke {
                        key: letter.into(), key_char: Some(letter.into()), modifiers: Modifiers::default(),
                    };
                    assert!(editor.program_form_key_down(&key, window, cx));
                    let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
                    let list = panel.modeless_forms[first].model.controls[0].list.as_ref().unwrap();
                    assert_eq!(list.selected, expected);
                }
                let enter = super::Keystroke { key: "enter".into(), key_char: None, modifiers: Modifiers::default() };
                for _ in 0..2 {
                    assert!(editor.program_form_key_down(&enter, window, cx));
                    editor.program_form_key_up(&super::KeyUpEvent { keystroke: enter.clone() }, window, cx);
                }
                let key = super::Keystroke {
                    key: "a".into(), key_char: None,
                    modifiers: Modifiers { shift: true, control: true, ..Default::default() },
                };
                editor.program_form_key_up(&super::KeyUpEvent { keystroke: key }, window, cx);
                let escape = super::Keystroke { key: "escape".into(), key_char: None, modifiers: Modifiers::default() };
                assert!(editor.program_form_key_down(&escape, window, cx));
                editor.program_form_key_up(&super::KeyUpEvent { keystroke: escape }, window, cx);
                let (_, sheet) = editor.current_sheet().unwrap();
                assert_eq!(sheet.cell(0, 6).unwrap().value, CellValue::Text("Click;13:0;Click;13:0;".into()));
                assert_eq!(sheet.cell(0, 7).unwrap().value, CellValue::Number(91.));
                assert_eq!(sheet.cell(0, 8).unwrap().value, CellValue::Text("65:3;".into()));
                assert_eq!(sheet.cell(0, 10).unwrap().value, CellValue::Text("Cancel".into()));
            });
        }).unwrap();
        app.update_window(*handle, |_, window, cx| {
            home.entity(cx).unwrap().update(cx, |editor, cx| {
                assert!(editor.focus_next_modeless_form(false, window, cx));
            });
        }).unwrap();
        app.run_until_parked();
        app.update_window(forms[1].1, |_, window, cx| {
            let editor = home.entity(cx).unwrap();
            let panel = editor.read(cx).wb().panels.vba_inspector.as_ref().unwrap();
            assert!(panel.modeless_forms[&forms[1].0].control_focus_at(0, cx).unwrap().is_focused(window));
        }).unwrap();
        app.update_window(forms[1].1, |_, window, cx| {
            home.entity(cx).unwrap().update(cx, |editor, cx| {
                let keystroke = super::Keystroke { key: "f4".into(), key_char: None, modifiers: Modifiers::default() };
                editor.program_form_key_up(&super::KeyUpEvent { keystroke }, window, cx);
                let (_, sheet) = editor.current_sheet().unwrap();
                assert_eq!(sheet.cell(1, 9).unwrap().value, CellValue::Text("Second:115:0".into()));
            });
            // Once the only editor disables itself the form receives KeyUp.
            window.blur(cx);
        }).unwrap();
        app.update_window(forms[1].1, |_, window, cx| {
            let editor = home.entity(cx).unwrap();
            editor.update(cx, |editor, cx| {
                let keystroke = super::Keystroke { key: "f3".into(), key_char: None, modifiers: Modifiers::default() };
                editor.program_form_key_up(&super::KeyUpEvent { keystroke }, window, cx);
                let (_, sheet) = editor.current_sheet().unwrap();
                assert_eq!(sheet.cell(0, 9).unwrap().value, CellValue::Text("Second:114:0".into()));
            });
        }).unwrap();
        app.update_window(*handle, |_, window, cx| {
            window.draw(cx).clear(cx);
            let editor = home.entity(cx).unwrap();
            let panel = editor.read(cx).wb().panels.vba_inspector.as_ref().unwrap();
            panel.modeless_forms[first].control_focus_at(1, cx).unwrap().focus(window, cx);
        }).unwrap();
        app.run_until_parked();
        app.update_window(*handle, |_, window, cx| {
            let editor = home.entity(cx).unwrap();
            editor.update(cx, |editor, cx| {
                let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
                let input = panel.modeless_forms[first].inputs[1].as_ref().unwrap().single.clone();
                let key = |letter: &str| super::Keystroke {
                    key: letter.into(), key_char: Some(letter.into()), modifiers: Modifiers::default(),
                };
                input.update(cx, |state, cx| state.set_selected_range(1..2, cx));
                let mut cut = key("x");
                cut.modifiers.control = true;
                assert!(editor.modeless_form_key_press(&cut, window, cx));
                let mut copy = key("c");
                copy.modifiers.control = true;
                assert!(!editor.modeless_form_key_press(&copy, window, cx));
                assert_eq!(input.read(cx).selected_range(), 1..2);
                assert!(editor.modeless_form_key_press(&key("x"), window, cx));
                assert_eq!(input.read(cx).value().as_str(), "accept");
                assert_eq!(input.read(cx).selected_range(), 1..2);
                assert!(editor.modeless_form_key_press(&key("a"), window, cx));
                assert_eq!(input.read(cx).value().as_str(), "aZcept");
            });
        }).unwrap();
        app.run_until_parked();
        app.update_window(*handle, |_, window, cx| {
            let editor = home.entity(cx).unwrap();
            editor.update(cx, |editor, cx| {
                let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
                let form = &panel.modeless_forms[first];
                let input = form.inputs[1].as_ref().unwrap().single.clone();
                let text_focus = form.control_focus_at(1, cx).unwrap();
                let previous_focus = form.control_focus_at(0, cx).unwrap();
                let key = |letter: &str| super::Keystroke {
                    key: letter.into(), key_char: Some(letter.into()), modifiers: Modifiers::default(),
                };
                assert!(!editor.program_form_key_down(&key("q"), window, cx));
                assert!(editor.program_form_key_down(&key("e"), window, cx));
                assert_eq!(input.read(cx).value().as_str(), "aZcept");
                assert!(editor.program_form_key_down(&key("b"), window, cx));
                let mut tab = super::Keystroke { key: "tab".into(), key_char: None, modifiers: Modifiers::default() };
                assert!(editor.program_form_key_down(&tab, window, cx));
                assert!(text_focus.is_focused(window));
                tab.modifiers.shift = true;
                assert!(editor.program_form_key_down(&tab, window, cx));
                assert!(previous_focus.is_focused(window));
                let (_, sheet) = editor.current_sheet().unwrap();
                // The failed event rolls its worksheet write back.
                assert_eq!(sheet.cell(0, 11).unwrap().value, CellValue::Text("24;3;120;97;113;".into()));
                assert_eq!(sheet.cell(0, 12).unwrap().value, CellValue::Text("66:0;9:0;9:1;".into()));
            });
        }).unwrap();
        let combo_index = app.update_window(*handle, |_, window, cx| {
            window.draw(cx).clear(cx);
            let editor = home.entity(cx).unwrap();
            let panel = editor.read(cx).wb().panels.vba_inspector.as_ref().unwrap();
            let form = &panel.modeless_forms[first];
            let index = form.model.controls.iter().position(|control| control.name == "InputCombo").unwrap();
            form.control_focus_at(index, cx).unwrap().focus(window, cx);
            index
        }).unwrap();
        app.run_until_parked();
        app.update_window(*handle, |_, window, cx| {
            let editor = home.entity(cx).unwrap();
            editor.update(cx, |editor, cx| {
                let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
                let input = panel.modeless_forms[first].inputs[combo_index].as_ref().unwrap().single.clone();
                let key = |letter: &str| super::Keystroke {
                    key: letter.into(), key_char: Some(letter.into()), modifiers: Modifiers::default(),
                };
                input.update(cx, |state, cx| state.set_selected_range(1..2, cx));
                assert!(editor.program_form_key_down(&key("x"), window, cx));
                assert_eq!(input.read(cx).value().as_str(), "AB");
                assert_eq!(input.read(cx).selected_range(), 1..2);
                assert!(editor.program_form_key_down(&key("a"), window, cx));
                assert_eq!(input.read(cx).value().as_str(), "AY");
            });
        }).unwrap();
        app.run_until_parked();
        app.update_window(*handle, |_, window, cx| {
            let editor = home.entity(cx).unwrap();
            editor.update(cx, |editor, cx| {
                let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
                let input = panel.modeless_forms[first].inputs[combo_index].as_ref().unwrap().single.clone();
                let key = super::Keystroke { key: "backspace".into(), key_char: None, modifiers: Modifiers::default() };
                input.update(cx, |state, cx| state.set_selected_range(1..2, cx));
                assert!(editor.program_form_key_down(&key, window, cx));
                assert_eq!(input.read(cx).value().as_str(), "AY");
                assert_eq!(input.read(cx).selected_range(), 1..2);
                assert!(editor.program_form_key_down(&key, window, cx));
                assert_eq!(input.read(cx).value().as_str(), "AZ");
            });
        }).unwrap();
        app.run_until_parked();
        app.update_window(*handle, |_, window, cx| {
            window.draw(cx).clear(cx);
            let editor = home.entity(cx).unwrap();
            editor.update(cx, |editor, cx| {
                let key = super::Keystroke { key: "b".into(), key_char: Some("b".into()), modifiers: Modifiers::default() };
                assert!(editor.program_form_key_down(&key, window, cx));
            });
        }).unwrap();
        app.run_until_parked();
        app.update(|cx| {
            let editor = home.entity(cx).unwrap();
            let editor = editor.read(cx);
            let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
            assert_eq!(panel.modeless_forms[first].model.controls[combo_index].input_text().as_deref(), Some("A"));
            let (_, sheet) = editor.current_sheet().unwrap();
            assert_eq!(sheet.cell(0, 13).unwrap().value, CellValue::Text("120;97;8;8;98;".into()));
        });
        for (id, handle, caption) in forms {
            if caption == "First" {
                app.update_window(handle, |_, window, cx| {
                    let editor = home.entity(cx).unwrap();
                    editor.update(cx, |editor, cx| {
                        editor.close_inspected_vba_form(window, cx);
                        let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
                        assert_eq!(panel.native_modeless_form(window), Some(id));
                    });
                }).unwrap();
                app.run_until_parked();
                assert_eq!(app.update(|cx| cx.windows().len()), 3);
            }
            app.update_window(handle, |_, window, cx| {
                let editor = home.entity(cx).unwrap();
                editor.update(cx, |editor, cx| {
                    let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
                    assert_eq!(panel.native_modeless_form(window), Some(id));
                    editor.close_inspected_vba_form(window, cx);
                    assert!(!editor.wb().panels.vba_inspector.as_ref().unwrap().modeless_forms.contains_key(&id));
                });
            }).unwrap();
            app.run_until_parked();
        }
        assert_eq!(app.update(|cx| cx.windows().len()), 1);
    }

    use super::{
        ControlAction, ControlKind, ListSelectionGesture, LiveForm, LiveFormExtPrivate, RuntimeForm, WorkbookMacro,
    };
    use crate::vba_host::{NumericControl, RuntimeControl};
    use gpui_kit::{Modifiers, px};
    use ibis_doc_model::{CellValue, Document, sheet_calc::sheet_of_slide};

    #[test]
    fn viewport_drag_uses_thumb_travel_and_preserves_the_grip_position() {
        for (position, expected) in [(-10., 0.), (15., 0.), (55., 0.5), (95., 1.), (110., 1.)] {
            assert_eq!(super::thumb_fraction(px(position), px(100.), px(15.), 0.2), Some(expected));
        }
        assert_eq!(super::thumb_fraction(px(50.), px(0.), px(15.), 0.2), None);
        assert_eq!(super::thumb_fraction(px(50.), px(100.), px(15.), 1.), None);
    }

    #[test]
    fn vba_hidden_form_retains_variables_and_reactivates_without_loading_again() {
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let runner = WorkbookMacro::load(
            r#"
Dim loaded As Long
Dim activated As Long

Private Sub UserForm_Initialize()
    loaded = loaded + 1
End Sub

Private Sub UserForm_Activate()
    activated = activated + 1
    Range("A1") = loaded
    Range("B1") = activated
End Sub

Private Sub HideWithState()
    Me.Tag = "persisted"
    Me.Hide
    Range("C1") = Me.Visible
End Sub

Private Sub UserForm_Deactivate()
    Range("D1") = Me.Tag
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    Range("E1") = CloseMode
End Sub
"#,
        )
        .unwrap();
        let mut form = LiveForm {
            model: RuntimeForm {
                font: None,
                tag: String::new(),
                name: "KeepState".into(),
                caption: "Keep State".into(),
                width: 100.,
                height: 100.,
                controls: Vec::new(),
                close_requested: false,
                visibility: Default::default(),
                abrupt_end: false,
                return_integer: None,
                focus: Default::default(),
            },
            runner,
            worksheet,
            inputs: Vec::new(),
            scrollbars: Vec::new(),
            step_repeat: None,
            scroll_drag: None,
            _subscriptions: Vec::new(),
            message: String::new(),
            combo_edit: None,
            workbook_events_enabled: true,
            pointer_capture: None,
            control_focus: Vec::new(),
            command_release: None,
        };
        assert!(!form.show(&mut document, &mut None).unwrap());
        form.event(&mut document, "HideWithState", &mut None)
            .unwrap();
        assert!(form.model.visibility.hide_requested);
        assert!(!form.deactivate_for_hide(&mut document, &mut None).unwrap());
        assert!(!form.activate(&mut document, &mut None).unwrap());
        assert_eq!(form.model.tag, "persisted");
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        let value = |col| sheet.cell(0, col).map(|cell| &cell.value);
        assert_eq!(value(0), Some(&CellValue::Number(1.)));
        assert_eq!(value(1), Some(&CellValue::Number(2.)));
        assert_eq!(value(2), Some(&CellValue::Bool(false)));
        assert_eq!(value(3), Some(&CellValue::Text("persisted".into())));
        assert_eq!(value(4), None);
    }
    use ibis_formats::{Kind, blank};

    #[test]
    fn vba_numeric_repeat_uses_five_initial_intervals_and_yields_at_zero_delay() {
        use std::time::Duration;

        assert_eq!(
            super::step_repeat_interval(50, true),
            Duration::from_millis(250)
        );
        assert_eq!(
            super::step_repeat_interval(50, false),
            Duration::from_millis(50)
        );
        assert_eq!(
            super::step_repeat_interval(0, false),
            Duration::from_millis(1)
        );
        assert_eq!(
            super::step_repeat_interval(i32::MAX, true).as_millis(),
            5 * i32::MAX as u128
        );
    }

    #[test]
    #[ignore = "requires IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE"]
    fn excel_userform_refedit_value_and_change_run_with_native_controls() {
        use crate::vba_inspector::{MAX_PROJECT_BYTES, inspect_project};

        let path = std::env::var_os("IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE").unwrap();
        let book = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let bytes = book
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(bytes.clone()).unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let mut document = Document::new(book.presentation);
        let worksheet = document.presentation().slides[0].id;
        let model = module
            .design
            .as_ref()
            .unwrap()
            .as_ref()
            .unwrap()
            .instantiate_for_workbook(
                &module.name,
                module.form_objects.as_deref().unwrap(),
                document.presentation(),
                worksheet,
            )
            .unwrap();
        let index = model
            .controls
            .iter()
            .position(|control| control.name == "RefEdit1")
            .unwrap();
        let control = &model.controls[index];
        assert!(control.kind == ControlKind::RefEdit);
        assert_eq!(control.input_text().as_deref(), Some(""));
        assert!(control.width > 100. && control.height > 10.);
        use crate::vba_inspector::form::{ControlEdit, ControlTarget, SiteBinding};
        let edited = crate::vba_inspector::writer::edit_form_controls(
            bytes,
            &module.name,
            &ControlEdit::SiteSource {
                target: ControlTarget::Root("RefEdit1".into()),
                binding: SiteBinding::ControlSource,
                source: "A2".into(),
            },
        ).unwrap();
        let saved = inspect_project(edited).unwrap();
        let picker = saved.iter().find(|item| item.name == module.name).unwrap();
        assert_eq!(picker.form_objects, module.form_objects);
        let reopened = picker.design.as_ref().unwrap().as_ref().unwrap()
            .instantiate_for_workbook(
                &picker.name,
                picker.form_objects.as_deref().unwrap(),
                document.presentation(),
                worksheet,
            )
            .unwrap();
        assert_eq!(reopened.controls.len(), model.controls.len());
        assert_eq!(reopened.controls[index].input_text().as_deref(), Some("February"));
        let runner = WorkbookMacro::load(
            r#"
Private Sub BindPicker()
    Range("D1").Value2 = "A2:A3"
    RefEdit1.ControlSource = "D1"
    On Error Resume Next
    RefEdit1.ControlSource = "D2:D3"
    Range("D2").Value2 = Err.Number
    On Error GoTo 0
    Range("D3").Value2 = RefEdit1.ControlSource
End Sub

Private Sub UnbindPicker()
    RefEdit1.Text = "A2:A4"
    Range("D4").Value2 = RefEdit1.Text
    Range("D5").Value2 = Range("D1").Value2
    Range("D1").Value2 = "A2:A7"
    Range("D6").Value2 = RefEdit1.Value
    RefEdit1.ControlSource = ""
    RefEdit1.Value = "A2:A5"
End Sub

Private Sub RefEdit1_Change()
    Range("B1").Value2 = TypeName(Me.RefEdit1)
    Range("B2").Value2 = Me.RefEdit1.Text
    Range("B3").Value2 = Range(Me.RefEdit1.Value).Cells(1, 1).Value2
    Range("B4").Value2 = Range("B4").Value2 + 1
End Sub
"#,
        )
        .unwrap();
        let mut form = LiveForm {
            model,
            runner,
            worksheet,
            inputs: Vec::new(),
            scrollbars: Vec::new(),
            step_repeat: None,
            scroll_drag: None,
            _subscriptions: Vec::new(),
            message: String::new(),
            combo_edit: None,
            workbook_events_enabled: true,
            pointer_capture: None,
            control_focus: Vec::new(),
            command_release: None,
        };
        let reference = "A2:A3";
        for _ in 0..2 {
            assert!(
                !form
                    .control_action(
                        &mut document,
                        index,
                        ControlAction::Text(reference.into()),
                        &mut None
                    )
                    .unwrap()
            );
        }
        assert_eq!(
            form.model.controls[index].input_text().as_deref(),
            Some(reference)
        );
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(
            sheet.cell(0, 1).unwrap().value,
            CellValue::Text("RefEdit".into())
        );
        assert_eq!(
            sheet.cell(1, 1).unwrap().value,
            CellValue::Text(reference.into())
        );
        assert_eq!(
            sheet.cell(2, 1).unwrap().value,
            CellValue::Text("February".into())
        );
        assert_eq!(sheet.cell(3, 1).unwrap().value, CellValue::Number(1.));

        form.event(&mut document, "BindPicker", &mut None).unwrap();
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(sheet.cell(1, 3).unwrap().value, CellValue::Number(380.));
        assert_eq!(sheet.cell(2, 3).unwrap().text, "D1");
        form.control_action(&mut document, index, ControlAction::Text("A2:A6".into()), &mut None).unwrap();
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(sheet.cell(0, 3).unwrap().text, "A2:A6");
        assert_eq!(sheet.cell(1, 1).unwrap().text, "A2:A6");
        assert_eq!(sheet.cell(3, 1).unwrap().value, CellValue::Number(2.));
        form.event(&mut document, "UnbindPicker", &mut None).unwrap();
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(sheet.cell(3, 3).unwrap().text, "A2:A4");
        assert_eq!(sheet.cell(4, 3).unwrap().text, "A2:A6");
        assert_eq!(sheet.cell(5, 3).unwrap().text, "A2:A7");
        assert_eq!(sheet.cell(0, 3).unwrap().text, "A2:A7");
        assert_eq!(form.model.controls[index].input_text().as_deref(), Some("A2:A5"));
    }

    #[test]
    fn vba_userform_key_events_preserve_order_and_allow_typed_cancellation() {
        use super::KeyAction;
        use crate::vba_host::{CommandKeys, RuntimeControl};
        use gpui_kit::{Keystroke, Modifiers};

        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let runner = WorkbookMacro::load(
            r#"
Option Explicit
Private previous As MSForms.ReturnInteger

Private Sub EditBox_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As MSForms.fmShiftState)
    Range("A1") = Range("A1").Value * 10 + 1
    Range("B1") = CInt(KeyCode)
    Range("C1") = Shift
    If KeyCode = vbKeyDelete Then KeyCode = 0
    If KeyCode = VBA.vbKeyF2 Then
        Set previous = KeyCode
        Err.Raise 5
    End If
    If KeyCode = vbKeyF3 Then
        On Error Resume Next
        previous.Value = 0
        Range("D1") = Err.Number
        Err.Clear
    End If
End Sub

Private Sub EditBox_KeyPress(ByVal KeyANSI As MSForms.ReturnInteger)
    Range("A1") = Range("A1").Value * 10 + 2
    If KeyANSI = vbKeyA Then KeyANSI = vbKeyZ
    If KeyANSI = vbKeyBack Then KeyANSI = 0
End Sub

Private Sub EditBox_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Range("A1") = Range("A1").Value * 10 + 3
    Range("E1") = KeyCode.Value
End Sub

Private Sub Accept_Click()
    Range("F1") = 1
End Sub

Private Sub CancelEdit_Click()
    Range("F1") = 2
End Sub

Private Sub Accept_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Range("G1") = KeyCode.Value
End Sub
"#,
        )
        .unwrap();
        let mut form = LiveForm {
            model: RuntimeForm {
                font: None,
                tag: String::new(),
                name: "Keys".into(),
                caption: "Keys".into(),
                width: 100.,
                height: 100.,
                controls: Vec::new(),
                close_requested: false,
                visibility: Default::default(),
                abrupt_end: false,
                return_integer: None,
                focus: Default::default(),
            },
            runner,
            worksheet,
            inputs: Vec::new(),
            scrollbars: Vec::new(),
            step_repeat: None,
            scroll_drag: None,
            _subscriptions: Vec::new(),
            message: String::new(),
            combo_edit: None,
            workbook_events_enabled: true,
            pointer_capture: None,
            control_focus: Vec::new(),
            command_release: None,
        };
        let key = |key: &str, text: Option<&str>, modifiers| Keystroke {
            key: key.into(),
            key_char: text.map(str::to_owned),
            modifiers,
        };
        let a = key(
            "a",
            Some("A"),
            Modifiers {
                shift: true,
                ..Default::default()
            },
        );
        let mut events = None;
        let mut fire = |document: &mut Document, key: &Keystroke, released| {
            form.fire_key(document, "EditBox", key, released, &mut events)
        };
        let numeric = |document: &Document, col| {
            sheet_of_slide(&document.presentation().slides[0])
                .unwrap()
                .cell(0, col)
                .unwrap()
                .value
                .clone()
        };
        assert!(matches!(
            fire(&mut document, &a, false).unwrap(),
            (KeyAction::Insert('Z'), false)
        ));
        assert_eq!(numeric(&document, 1), CellValue::Number(65.));
        assert_eq!(numeric(&document, 2), CellValue::Number(1.));
        assert!(matches!(
            fire(&mut document, &a, true).unwrap(),
            (KeyAction::Continue, false)
        ));
        assert_eq!(numeric(&document, 0), CellValue::Number(123.));
        assert_eq!(numeric(&document, 4), CellValue::Number(65.));

        for key_name in ["delete", "backspace"] {
            let pressed = key(key_name, None, Modifiers::default());
            assert!(matches!(
                fire(&mut document, &pressed, false).unwrap(),
                (KeyAction::Suppress, false)
            ));
        }
        assert_eq!(numeric(&document, 0), CellValue::Number(123112.));
        let f2 = key("f2", None, Modifiers::default());
        let f3 = key("f3", None, Modifiers::default());
        assert!(fire(&mut document, &f2, false).is_err());
        assert_eq!(numeric(&document, 0), CellValue::Number(123112.));
        assert!(matches!(
            fire(&mut document, &f3, false).unwrap(),
            (KeyAction::Continue, false)
        ));
        assert_eq!(numeric(&document, 3), CellValue::Number(91.));

        let button = |name: &str, keys| RuntimeControl {
            state: crate::vba_host::FormControlState::DesignTime,
            editing: Default::default(),
            tab_index: -1,
            tab_stop: false,
            parent: None,
            name: name.into(),
            kind: ControlKind::Button(keys),
            caption: name.into(),
            value: String::new(),
            triple_state: false,
            group: String::new(),
            tag: String::new(),
            tooltip: String::new(),
            list: None,
            picture: None,
            tabs: None,
            width: 20.,
            height: 20.,
            left: 0.,
            top: 0.,
            visible: true,
            enabled: true,
        };
        form.model.controls = vec![
            button(
                "Accept",
                CommandKeys {
                    default: true,
                    cancel: false,
                    ..Default::default()
                },
            ),
            button(
                "CancelEdit",
                CommandKeys {
                    default: false,
                    cancel: true,
                    ..Default::default()
                },
            ),
        ];
        let accept = form.command_for_key("enter", None).unwrap();
        assert_eq!(accept, 0);
        form.model.controls[0].tab_index = 1;
        form.model.controls[1].tab_index = 0;
        form.model.controls[0].tab_stop = true;
        form.model.controls[1].tab_stop = true;
        assert_eq!(form.tab_target(None, false), Some(1));
        assert_eq!(form.tab_target(Some(1), false), Some(0));
        assert_eq!(form.tab_target(Some(0), false), Some(1));
        assert_eq!(form.tab_target(None, true), Some(0));
        form.model.controls[1].tab_stop = false;
        assert_eq!(form.tab_target(None, false), Some(0));
        assert_eq!(form.tab_target(Some(1), true), Some(0));
        form.control_action(&mut document, accept, ControlAction::Click, &mut None)
            .unwrap();
        let enter = key("enter", None, Modifiers::default());
        form.fire_key(&mut document, "Accept", &enter, true, &mut None)
            .unwrap();
        assert_eq!(numeric(&document, 5), CellValue::Number(1.));
        assert_eq!(numeric(&document, 6), CellValue::Number(13.));
        assert_eq!(form.command_for_key("enter", Some(1)), Some(1));
        let cancel = form.command_for_key("escape", Some(0)).unwrap();
        assert_eq!(cancel, 1);
        form.control_action(&mut document, cancel, ControlAction::Click, &mut None)
            .unwrap();
        assert_eq!(numeric(&document, 5), CellValue::Number(2.));
        form.model.controls[0].enabled = false;
        form.model.controls[1].visible = false;
        assert_eq!(form.tab_target(None, false), None);
        assert_eq!(form.command_for_key("enter", None), None);
        assert_eq!(form.command_for_key("escape", None), None);

        let make_tabbable = |control: &mut RuntimeControl, index, parent| {
            control.tab_index = index;
            control.tab_stop = true;
            control.enabled = true;
            control.visible = true;
            control.parent = parent;
        };
        make_tabbable(&mut form.model.controls[0], 0, Some(2));
        make_tabbable(&mut form.model.controls[1], 1, Some(2));
        let mut frame = form.model.controls[0].clone();
        frame.kind = ControlKind::Frame;
        make_tabbable(&mut frame, 0, None);
        let mut outside = form.model.controls[1].clone();
        make_tabbable(&mut outside, 1, None);
        form.model.controls.extend([frame, outside]);
        assert_eq!(form.tab_target(Some(1), false), Some(3));
        assert_eq!(form.tab_target(Some(0), true), Some(3));
        form.model.visibility.tab_cycles.insert(Some(2));
        assert_eq!(form.tab_target(Some(1), false), Some(0));
        assert_eq!(form.tab_target(Some(0), true), Some(1));
        assert_eq!(form.tab_target(Some(3), false), Some(0));
        assert_eq!(super::form_tab_route(&form.model, Some(3), false), (Some(0), true));
        assert_eq!(super::form_tab_route(&form.model, Some(1), false), (Some(0), false));
        form.model.visibility.tab_cycles.insert(None);
        assert_eq!(super::form_tab_route(&form.model, Some(3), false), (Some(0), false));
        form.model.controls[0].enabled = false;
        assert_eq!(form.tab_target(Some(1), false), Some(1));
        assert!(form.model.return_integer.is_none());
    }

    #[test]
    fn vba_userform_pointer_keeps_capture_and_emits_msforms_arguments() {
        use super::{PointerInput, PointerLayout, PointerPhase};
        use gpui_kit::{Bounds, Modifiers, point, px, size};

        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let runner = WorkbookMacro::load(
            r#"
Private Sub UserForm_MouseDown(ByVal Button As MSForms.fmButton, ByVal Shift As fmShiftState, ByVal X As Single, ByVal Y As Single)
    Range("A1").Value2 = Button + Shift * 10
    Range("B1").Value2 = X + Y * 100
End Sub
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Range("C1").Value2 = Button + Shift * 10
    Range("D1").Value2 = X + Y * 100
End Sub
Private Sub UserForm_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Range("E1").Value2 = Range("E1").Value2 * 10 + Button
End Sub
Private Sub Tabs_MouseDown(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Range("F1").Value2 = Index
    Range("G1").Value2 = X + Y * 100
End Sub
Private Sub Tabs_MouseUp(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Range("H1").Value2 = Index
End Sub
"#,
        ).unwrap();
        let mut form = LiveForm {
            model: RuntimeForm {
                font: None,
                tag: String::new(),
                name: "PointerProbe".into(),
                caption: "PointerProbe".into(),
                width: 100.,
                height: 100.,
                controls: vec![RuntimeControl {
                    state: crate::vba_host::FormControlState::DesignTime,
                    name: "Tabs".into(),
                    caption: String::new(),
                    kind: ControlKind::TabStrip,
                    left: 0.,
                    top: 0.,
                    width: 80.,
                    height: 24.,
                    visible: true,
                    enabled: true,
                    parent: None,
                    value: String::new(),
                    editing: Default::default(),
                    tab_index: -1,
                    tab_stop: false,
                    triple_state: false,
                    group: String::new(),
                    tag: String::new(),
                    tooltip: String::new(),
                    list: None,
                    picture: None,
                    tabs: None,
                }],
                close_requested: false,
                visibility: Default::default(),
                abrupt_end: false,
                return_integer: None,
                focus: Default::default(),
            },
            runner,
            worksheet,
            inputs: Vec::new(),
            scrollbars: Vec::new(),
            step_repeat: None,
            scroll_drag: None,
            _subscriptions: Vec::new(),
            message: String::new(),
            combo_edit: None,
            workbook_events_enabled: true,
            pointer_capture: None,
            control_focus: Vec::new(),
            command_release: None,
        };

        let layout = PointerLayout::default();
        layout.surface.set(Some(Bounds::new(
            point(px(20.), px(40.)),
            size(px(100.), px(100.)),
        )));
        let clipped = Bounds::new(point(px(45.), px(60.)), size(px(3.), px(4.)));
        layout.track(0, None).set(Some((clipped.origin, clipped)));
        assert_eq!(
            layout.target(point(px(46.), px(63.))).unwrap().control,
            Some(0)
        );
        assert_eq!(
            layout.target(point(px(41.), px(63.))).unwrap().control,
            None
        );
        let start = point(px(24.), px(48.));
        let outside = point(px(12.), px(28.));
        let mut handle = |phase, pos, shift| {
            let (target, kind, button) = form.route_pointer(layout.target(pos), phase).unwrap();
            let procedure = form.pointer_procedure(target, kind).unwrap();
            form.fire_pointer(
                &mut document,
                &procedure,
                target,
                button,
                PointerInput {
                    position: pos,
                    modifiers: shift,
                },
                &mut None,
            )
            .unwrap();
        };
        handle(PointerPhase::Down(1), start, Modifiers::default());
        handle(
            PointerPhase::Down(2),
            start,
            Modifiers {
                shift: true,
                alt: true,
                ..Default::default()
            },
        );
        handle(
            PointerPhase::Move,
            outside,
            Modifiers {
                control: true,
                ..Default::default()
            },
        );
        handle(PointerPhase::Up(1), outside, Modifiers::default());
        handle(PointerPhase::Up(2), outside, Modifiers::default());
        layout
            .track(0, Some(2))
            .set(Some((clipped.origin, clipped)));
        let tab_hit = point(px(47.), px(63.));
        handle(PointerPhase::Down(1), tab_hit, Modifiers::default());
        handle(PointerPhase::Up(1), outside, Modifiers::default());
        assert!(form.route_pointer(None, PointerPhase::Move).is_none());
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        for (column, value) in [52., 603., 23., -906., 12., 2., 226.5, 2.]
            .into_iter()
            .enumerate()
        {
            assert_eq!(
                sheet.cell(0, column as u32).unwrap().value,
                CellValue::Number(value)
            );
        }
    }

    #[test]
    fn repeats_image_tiles_across_the_visible_clip_from_the_alignment_anchor() {
        use super::image_tile_indices;
        use gpui_kit::px;

        assert_eq!(image_tile_indices(px(0.), px(32.), px(0.), px(80.)), 0..3);
        assert_eq!(image_tile_indices(px(32.), px(64.), px(0.), px(96.)), -1..1);
        assert_eq!(image_tile_indices(px(0.), px(16.), px(72.), px(13.)), 4..6);
        assert!(image_tile_indices(px(0.), px(0.), px(0.), px(80.)).is_empty());
    }

    #[test]
    fn numeric_controls_dispatch_change_and_spin_events_and_use_reverse_ranges() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let runner = WorkbookMacro::load(
            r#"
Private Sub Spin_Change()
    Range("A1") = Range("A1").Value2 + 1
End Sub
Private Sub Spin_SpinUp()
    Range("B1") = Spin.Value
End Sub
Private Sub Spin_SpinDown()
    Range("C1") = Spin.Value
End Sub
Private Sub Scroll_Change()
    Range("A2") = Scroll.Value
End Sub
Private Sub Scroll_Scroll()
    Range("D2") = Scroll.Value
End Sub
Private Sub CheckProperties()
    Spin.Value = 2.5
    On Error Resume Next
    Spin.Value = 200
    Range("D1") = Err.Number
    Range("E1") = Spin.Value
    Range("B2") = Scroll.Max
    Range("C2") = Scroll.LargeChange
End Sub
Private Sub AddNumericControls()
    Dim spinNew As MSForms.SpinButton
    Dim scrollNew As MSForms.ScrollBar
    Set spinNew = Me.Controls.Add("Forms.SpinButton.1", "LiveSpin")
    Set scrollNew = Me.Controls.Add("MSForms.ScrollBar.1", "LiveScroll")
    Range("A3") = spinNew.Max
    Range("B3") = scrollNew.Max
    spinNew.SmallChange = 2
    scrollNew.Max = 20
    scrollNew.LargeChange = 5
End Sub
Private Sub BindLiveControls()
    Me.Controls("LiveSpin").ControlSource = "F3"
    Me.Controls("LiveScroll").ControlSource = "G3"
End Sub
Private Sub LiveSpin_SpinUp()
    Range("E3") = Me.Controls("LiveSpin").Value
End Sub
Private Sub LiveScroll_Change()
    Range("C3") = Me.Controls("LiveScroll").Value
End Sub
Private Sub LiveScroll_Scroll()
    Range("D3") = Me.Controls("LiveScroll").Value
End Sub
"#,
        )
        .unwrap();
        let control = |name: &str, min, max, large_change| RuntimeControl {
            state: crate::vba_host::FormControlState::DesignTime,
            editing: Default::default(),
            tab_index: -1,
            tab_stop: false,
            parent: None,
            name: name.into(),
            kind: ControlKind::Numeric(NumericControl {
                min,
                max,
                small_change: 3,
                large_change,
                orientation: -1,
                delay: 50,
            }),
            caption: String::new(),
            value: "0".into(),
            triple_state: false,
            group: String::new(),
            tag: String::new(),
            tooltip: String::new(),
            list: None,
            picture: None,
            tabs: None,
            width: 20.,
            height: 70.,
            left: 0.,
            top: 0.,
            visible: true,
            enabled: true,
        };
        let mut form = LiveForm {
            model: RuntimeForm {
                font: None,
                tag: String::new(),
                name: "NumericProbe".into(),
                caption: "NumericProbe".into(),
                width: 100.,
                height: 100.,
                controls: vec![
                    control("Spin", 0, 4, None),
                    control("Scroll", 10, -10, Some(6)),
                ],
                close_requested: false,
                visibility: Default::default(),
                abrupt_end: false,
                return_integer: None,
                focus: Default::default(),
            },
            runner,
            worksheet,
            inputs: Vec::new(),
            scrollbars: Vec::new(),
            step_repeat: None,
            scroll_drag: None,
            _subscriptions: Vec::new(),
            message: String::new(),
            combo_edit: None,
            workbook_events_enabled: true,
            pointer_capture: None,
            control_focus: Vec::new(),
            command_release: None,
        };
        for (index, forward, page) in [
            (0, true, false),
            (0, true, false),
            (0, true, false),
            (0, false, false),
            (1, true, true),
        ] {
            assert!(
                !form
                    .control_action(
                        &mut document,
                        index,
                        ControlAction::Step { forward, page },
                        &mut None,
                    )
                    .unwrap()
            );
        }
        form.event(&mut document, "CheckProperties", &mut None)
            .unwrap();
        {
            let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
            assert_eq!(sheet.cell(1, 0).unwrap().value, CellValue::Number(-6.));
            assert!(sheet.cell(1, 3).is_none());
        }
        form.control_action(&mut document, 1, ControlAction::Scroll(0.25), &mut None)
            .unwrap();
        {
            let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
            assert_eq!(sheet.cell(1, 0).unwrap().value, CellValue::Number(-6.));
            assert_eq!(sheet.cell(1, 3).unwrap().value, CellValue::Number(5.));
        }
        form.control_action(&mut document, 1, ControlAction::ReleaseScroll, &mut None)
            .unwrap();
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        for (row, column, value) in [
            (0, 0, 4.),
            (0, 1, 4.),
            (0, 2, 1.),
            (0, 3, 380.),
            (0, 4, 2.),
            (1, 0, 5.),
            (1, 1, -10.),
            (1, 2, 6.),
            (1, 3, 5.),
        ] {
            assert_eq!(
                sheet.cell(row, column).unwrap().value,
                CellValue::Number(value)
            );
        }
        let spin_keys = super::selection_keys(&form.model.controls[0]).unwrap();
        let scroll_keys = super::selection_keys(&form.model.controls[1]).unwrap();
        let key = |name| gpui_kit::Keystroke::parse(name).unwrap();
        assert!(spin_keys.action(&key("home")).is_none());
        assert!(scroll_keys.action(&key("ctrl-down")).is_none());
        for (index, keys, name, expected) in [
            (0, spin_keys, "down", 0),
            (0, spin_keys, "up", 3),
            (1, scroll_keys, "home", 10),
            (1, scroll_keys, "down", 7),
            (1, scroll_keys, "pagedown", 1),
            (1, scroll_keys, "end", -10),
            (1, scroll_keys, "pageup", -4),
        ] {
            let action = keys.action(&key(name)).unwrap();
            form.control_action(&mut document, index, action, &mut None).unwrap();
            assert_eq!(form.model.controls[index].numeric_value(), expected, "{name}");
        }
        form.model.controls[1].editing.locked = true;
        let action = scroll_keys.action(&key("home")).unwrap();
        form.control_action(&mut document, 1, action, &mut None).unwrap();
        assert_eq!(form.model.controls[1].numeric_value(), -4);
        form.model.controls[1].editing.locked = false;
        form.event(&mut document, "AddNumericControls", &mut None)
            .unwrap();
        let spin = form.tab_target(None, false).unwrap();
        let scroll = form.tab_target(Some(spin), false).unwrap();
        assert_eq!((spin, scroll), (2, 3));
        assert_eq!(form.model.controls[spin].numeric_value(), 0);
        assert_eq!(form.model.controls[scroll].numeric_value(), 0);
        for (index, action) in [
            (
                spin,
                ControlAction::Step {
                    forward: true,
                    page: false,
                },
            ),
            (scroll, ControlAction::Scroll(0.5)),
            (scroll, ControlAction::ReleaseScroll),
            (
                scroll,
                ControlAction::Step {
                    forward: true,
                    page: true,
                },
            ),
        ] {
            form.control_action(&mut document, index, action, &mut None)
                .unwrap();
        }
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        for (column, value) in [100., 32_767., 15., 10., 2.].into_iter().enumerate() {
            assert_eq!(
                sheet.cell(2, column as u32).unwrap().value,
                CellValue::Number(value)
            );
        }
        form.event(&mut document, "BindLiveControls", &mut None).unwrap();
        for (index, action) in [
            (spin, ControlAction::Step { forward: true, page: false }),
            (scroll, ControlAction::Scroll(0.25)),
        ] {
            form.control_action(&mut document, index, action, &mut None).unwrap();
        }
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        // Scroll changes the cell immediately, but Change waits for release.
        for (column, value) in [(2, 0.), (3, 5.), (4, 2.), (5, 2.), (6, 5.)] {
            assert_eq!(sheet.cell(2, column).unwrap().value, CellValue::Number(value));
        }
        form.control_action(&mut document, scroll, ControlAction::ReleaseScroll, &mut None).unwrap();
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(sheet.cell(2, 2).unwrap().value, CellValue::Number(5.));
    }

    #[test]
    fn combo_box_dropdown_selection_updates_value_and_dispatches_handlers() {
        verify_combo_box_input(false);
    }

    #[test]
    fn editable_combo_box_preserves_free_text_and_resolves_exact_rows() {
        verify_combo_box_input(true);
    }

    fn verify_combo_box_input(editable: bool) {
        use crate::vba_host::{ListBox, RuntimeControl};
        use ibis_doc_model::{CellValue, Document, sheet_calc::sheet_of_slide};
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let mut form = LiveForm {
            model: RuntimeForm {
                font: None,
                tag: String::new(),
                name: "Form1".into(),
                caption: "Choose".into(),
                width: 180.,
                height: 150.,
                controls: vec![RuntimeControl {
                    state: crate::vba_host::FormControlState::DesignTime,
                    editing: Default::default(),
                    tab_index: -1,
                    tab_stop: false,
                    parent: None,
                    name: "Choice".into(),
                    kind: ControlKind::ComboBox { editable },
                    caption: String::new(),
                    value: String::new(),
                    triple_state: false,
                    group: String::new(),
                    tag: String::new(),
                    tooltip: String::new(),
                    picture: None,
                    tabs: None,
                    list: Some(if editable {
                        ListBox::editable("Preset".into())
                    } else {
                        ListBox::default()
                    }),
                    width: 120.,
                    height: 18.,
                    left: 2.,
                    top: 2.,
                    visible: true,
                    enabled: true,
                }],
                close_requested: false,
                visibility: Default::default(),
                abrupt_end: false,
                return_integer: None,
                focus: Default::default(),
            },
            runner: WorkbookMacro::load(
                r#"
Option Explicit
Private Sub UserForm_Initialize()
    Dim choiceBox As MSForms.ComboBox
    Set choiceBox = Me.Choice
    choiceBox.AddItem "One"
    choiceBox.AddItem Item:="Two"
    Range("A1") = choiceBox.Style
    Range("A2") = choiceBox.Text
    choiceBox.Value = "One"
End Sub
Private Sub Choice_Change()
    Range("B1") = Choice.Value
End Sub
Private Sub Choice_Click()
    Range("C1") = Range("B1").Value2 & ":" & Choice.Text
End Sub
Private Sub SetComboText()
    Choice.Text = "one"
    Range("B2") = Choice.ListIndex
End Sub
Private Sub ConfigureInput()
    Choice.MaxLength = 3
    Choice.Locked = True
    Choice.Text = "By macro"
    Range("D2") = Choice.TextLength
    Range("D3") = Choice.MaxLength
    Range("D4") = Choice.Locked
    Range("D5") = Choice.MatchFound
    On Error Resume Next
    Choice.MaxLength = -1
    Range("D6") = Err.Number
End Sub
Private Sub UnlockInput()
    Choice.Locked = False
End Sub
Private Sub ReadMatch()
    Range("D7") = Choice.MatchFound
    Range("D8") = Choice.TextLength
End Sub
Private Sub RequireMatch()
    Choice.MatchRequired = True
    Range("D9") = Choice.MatchRequired
End Sub
Private Sub EnableAutoTab()
    Choice.AutoTab = True
    Choice.MatchRequired = False
    Range("D10") = Choice.AutoTab
End Sub
"#,
            )
            .unwrap(),
            worksheet,
            inputs: vec![None],
            scrollbars: vec![None],
            step_repeat: None,
            scroll_drag: None,
            _subscriptions: Vec::new(),
            message: String::new(),
            combo_edit: None,
            workbook_events_enabled: true,
            pointer_capture: None,
            control_focus: Vec::new(),
            command_release: None,
        };
        form.event(&mut document, "UserForm_Initialize", &mut None)
            .unwrap();
        form.control_action(
            &mut document,
            0,
            ControlAction::SelectListRow(2, ListSelectionGesture::Select),
            &mut None,
        )
        .unwrap();
        assert_eq!(
            form.model.controls[0].list.as_ref().unwrap().selected,
            Some(0)
        );
        form.control_action(
            &mut document,
            0,
            ControlAction::SelectListRow(1, ListSelectionGesture::Select),
            &mut None,
        )
        .unwrap();
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(
            sheet.cell(0, 0).unwrap().value,
            CellValue::Number(if editable { 0. } else { 2. })
        );
        assert_eq!(
            sheet.cell(0, 1).unwrap().value,
            CellValue::Text("Two".into())
        );
        assert_eq!(
            sheet.cell(0, 2).unwrap().value,
            CellValue::Text("Two:Two".into())
        );
        if editable {
            assert_eq!(
                sheet.cell(1, 0).unwrap().value,
                CellValue::Text("Preset".into())
            );
            form.control_action(
                &mut document,
                0,
                ControlAction::Text("Custom".into()),
                &mut None,
            )
            .unwrap();
            let list = form.model.controls[0].list.as_ref().unwrap();
            assert_eq!(list.selected, None);
            assert_eq!(list.text(), "Custom");
            let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
            assert_eq!(
                sheet.cell(0, 1).unwrap().value,
                CellValue::Text("Custom".into())
            );
            assert_eq!(
                sheet.cell(0, 2).unwrap().value,
                CellValue::Text("Two:Two".into())
            );
            form.event(&mut document, "SetComboText", &mut None)
                .unwrap();
            assert_eq!(form.model.controls[0].input_text().as_deref(), Some("One"));
            let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
            assert_eq!(sheet.cell(1, 1).unwrap().value, CellValue::Number(0.));

            form.event(&mut document, "ConfigureInput", &mut None)
                .unwrap();
            form.control_action(
                &mut document,
                0,
                ControlAction::Text("One".into()),
                &mut None,
            )
            .unwrap();
            form.control_action(
                &mut document,
                0,
                ControlAction::SelectListRow(0, ListSelectionGesture::Select),
                &mut None,
            )
            .unwrap();
            assert_eq!(
                form.model.controls[0].input_text().as_deref(),
                Some("By macro")
            );
            form.event(&mut document, "UnlockInput", &mut None).unwrap();
            form.control_action(
                &mut document,
                0,
                ControlAction::Text("A😀B".into()),
                &mut None,
            )
            .unwrap();
            assert_eq!(form.model.controls[0].input_text().as_deref(), Some("A😀"));
            form.control_action(
                &mut document,
                0,
                ControlAction::Text("One more".into()),
                &mut None,
            )
            .unwrap();
            form.event(&mut document, "ReadMatch", &mut None).unwrap();
            let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
            for (row, expected) in [
                (1, CellValue::Number(8.)),
                (2, CellValue::Number(3.)),
                (3, CellValue::Bool(true)),
                (4, CellValue::Bool(false)),
                (5, CellValue::Number(380.)),
                (6, CellValue::Bool(true)),
                (7, CellValue::Number(3.)),
            ] {
                assert_eq!(sheet.cell(row, 3).unwrap().value, expected);
            }

            form.event(&mut document, "RequireMatch", &mut None)
                .unwrap();
            assert!(form.model.controls[0].editing.match_required);
            form.focus_input(0).unwrap();
            form.control_action(
                &mut document,
                0,
                ControlAction::Text("Wrong".into()),
                &mut None,
            )
            .unwrap();
            assert_eq!(form.model.controls[0].input_text().as_deref(), Some("Wro"));
            assert_eq!(form.finish_combo_edit(None), Err(0));
            assert_eq!(form.focus_input(1), Err(0));
            form.control_action(&mut document, 0, ControlAction::CancelEdit, &mut None)
                .unwrap();
            assert_eq!(form.model.controls[0].input_text().as_deref(), Some("One"));
            assert_eq!(form.finish_combo_edit(None), Ok(()));
            form.focus_input(0).unwrap();
            form.control_action(
                &mut document,
                0,
                ControlAction::Text("Wrong".into()),
                &mut None,
            )
            .unwrap();
            form.control_action(
                &mut document,
                0,
                ControlAction::SelectListRow(1, ListSelectionGesture::Select),
                &mut None,
            )
            .unwrap();
            assert_eq!(form.model.controls[0].input_text().as_deref(), Some("Two"));
            assert_eq!(form.finish_combo_edit(None), Ok(()));
            let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
            assert_eq!(sheet.cell(8, 3).unwrap().value, CellValue::Bool(true));
            form.event(&mut document, "EnableAutoTab", &mut None).unwrap();
            let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
            assert_eq!(sheet.cell(9, 3).unwrap().value, CellValue::Bool(true));
            for (index, enabled) in [(1, false), (2, true)] {
                let mut control = form.model.controls[0].clone();
                control.name = format!("Next{index}");
                control.tab_index = index;
                control.tab_stop = true;
                control.enabled = enabled;
                form.model.controls.push(control);
            }
            form.model.controls[0].tab_index = 0;
            form.model.controls[0].tab_stop = true;
            form.model.observe_control_focus(Some(0));
            for (value, focus) in [("A", None), ("A😀X", Some(2)), ("B😀", None)] {
                form.control_action(
                    &mut document, 0, ControlAction::Text(value.into()), &mut None,
                ).unwrap();
                assert_eq!(form.model.take_requested_focus(), focus);
                assert_eq!(form.model.active_control(None), Some(0));
            }
        }
    }

    #[test]
    fn list_box_programmatic_and_user_selection_dispatch_events() {
        use crate::vba_host::{ListBox, RuntimeControl};
        use ibis_doc_model::{CellValue, Document, sheet_calc::sheet_of_slide};
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let mut form = LiveForm {
            model: RuntimeForm {
                font: None,
                tag: String::new(),
                name: "Form1".into(),
                caption: "List".into(),
                width: 180.,
                height: 150.,
                controls: vec![RuntimeControl {
                    state: crate::vba_host::FormControlState::DesignTime,
                    editing: Default::default(),
                    tab_index: -1,
                    tab_stop: false,
                    parent: None,
                    name: "Entries".into(),
                    kind: ControlKind::ListBox,
                    caption: String::new(),
                    value: String::new(),
                    triple_state: false,
                    group: String::new(),
                    tag: String::new(),
                    tooltip: String::new(),
                    list: Some(ListBox::default()),
                    picture: None,
                    tabs: None,
                    width: 120.,
                    height: 80.,
                    left: 2.,
                    top: 2.,
                    visible: true,
                    enabled: true,
                }],
                close_requested: false,
                visibility: Default::default(),
                abrupt_end: false,
                return_integer: None,
                focus: Default::default(),
            },
            runner: WorkbookMacro::load(
                r#"
Option Explicit
Private Sub UserForm_Initialize()
    Dim list As MSForms.ListBox
    Set list = Me.Entries
    list.Locked = True
    list.AddItem "Alpha"
    list.AddItem Item:="Gamma"
    list.AddItem "Beta", 1
    list.ListIndex = 1
    list.List(1, 0) = "Changed"
    list.RemoveItem 0
    Range("A1") = list.ListCount & ":" & list.ListIndex & ":" & list.Selected(0)
    On Error Resume Next
    list.List(4, 0) = "Invalid"
    Range("A2") = Err.Number
End Sub
Private Sub UnlockList()
    Entries.Locked = False
End Sub
Private Sub Entries_Change()
    If IsNull(Entries.Value) Then
        Range("B1") = "empty"
    Else
        Range("B1") = Entries.Value
    End If
End Sub
Private Sub Entries_Click()
    Range("C1") = Entries.Text
End Sub
Private Sub ResetList()
    Entries.Clear
End Sub
Private Sub ConfigureMulti()
    Entries.MultiSelect = fmMultiSelectMulti
End Sub
Private Sub ConfigureExtended()
    Entries.MultiSelect = fmMultiSelectExtended
End Sub
"#,
            )
            .unwrap(),
            worksheet,
            inputs: vec![None],
            scrollbars: vec![None],
            step_repeat: None,
            scroll_drag: None,
            _subscriptions: Vec::new(),
            message: String::new(),
            combo_edit: None,
            workbook_events_enabled: true,
            pointer_capture: None,
            control_focus: Vec::new(),
            command_release: None,
        };
        let cell = |document: &Document, row, column| {
            sheet_of_slide(document.presentation().slide(worksheet).unwrap())
                .unwrap()
                .cell(row, column)
                .map(|cell| cell.value.clone())
        };
        form.event(&mut document, "UserForm_Initialize", &mut None)
            .unwrap();
        assert_eq!(
            cell(&document, 0, 0),
            Some(CellValue::Text("2:0:True".into()))
        );
        assert_eq!(cell(&document, 1, 0), Some(CellValue::Number(381.)));
        assert_eq!(
            cell(&document, 0, 1),
            Some(CellValue::Text("Changed".into()))
        );
        assert!(form.model.controls[0].editing.locked);
        form.control_action(
            &mut document, 0, ControlAction::SelectListRow(1, ListSelectionGesture::Select), &mut None,
        ).unwrap();
        assert_eq!(form.model.controls[0].list.as_ref().unwrap().selected, Some(0));
        assert_eq!(cell(&document, 0, 1), Some(CellValue::Text("Changed".into())));
        form.event(&mut document, "UnlockList", &mut None).unwrap();
        assert_eq!(cell(&document, 0, 2), None);
        form.control_action(
            &mut document,
            0,
            ControlAction::SelectListRow(1, ListSelectionGesture::Select),
            &mut None,
        )
        .unwrap();
        assert_eq!(cell(&document, 0, 1), Some(CellValue::Text("Gamma".into())));
        assert_eq!(cell(&document, 0, 2), Some(CellValue::Text("Gamma".into())));
        form.event(&mut document, "ConfigureMulti", &mut None)
            .unwrap();
        form.control_action(
            &mut document,
            0,
            ControlAction::SelectListRow(0, ListSelectionGesture::Select),
            &mut None,
        )
        .unwrap();
        let entries = form.model.controls[0].list.as_ref().unwrap();
        assert!(entries.row_is_selected(0) && entries.row_is_selected(1));
        form.control_action(
            &mut document,
            0,
            ControlAction::MoveListFocus {
                forward: true,
                boundary: false,
                gesture: ListSelectionGesture::Select,
            },
            &mut None,
        )
        .unwrap();
        assert_eq!(
            form.model.controls[0].list.as_ref().unwrap().selected,
            Some(1)
        );
        form.control_action(
            &mut document,
            0,
            ControlAction::SelectFocusedListRow(ListSelectionGesture::Toggle),
            &mut None,
        )
        .unwrap();
        let entries = form.model.controls[0].list.as_ref().unwrap();
        assert!(entries.row_is_selected(0) && !entries.row_is_selected(1));
        assert_eq!(entries.selected, Some(1));
        assert_eq!(cell(&document, 0, 1), Some(CellValue::Text("empty".into())));
        form.event(&mut document, "ConfigureExtended", &mut None)
            .unwrap();
        let plain = super::list_selection_modifiers(Modifiers::default());
        let shift = super::list_selection_modifiers(Modifiers {
            shift: true,
            ..Default::default()
        });
        let ctrl = super::list_selection_modifiers(Modifiers {
            control: true,
            ..Default::default()
        });
        form.control_action(
            &mut document,
            0,
            ControlAction::SelectListRow(0, plain),
            &mut None,
        )
        .unwrap();
        form.control_action(
            &mut document,
            0,
            ControlAction::MoveListFocus {
                forward: true,
                boundary: false,
                gesture: shift,
            },
            &mut None,
        )
        .unwrap();
        let entries = form.model.controls[0].list.as_ref().unwrap();
        assert!(entries.row_is_selected(0) && entries.row_is_selected(1));
        form.control_action(
            &mut document,
            0,
            ControlAction::SelectListRow(0, ctrl),
            &mut None,
        )
        .unwrap();
        let entries = form.model.controls[0].list.as_ref().unwrap();
        assert!(!entries.row_is_selected(0) && entries.row_is_selected(1));
        assert_eq!(entries.selected, Some(0));
        form.event(&mut document, "ResetList", &mut None).unwrap();
        assert_eq!(cell(&document, 0, 1), Some(CellValue::Text("empty".into())));
        assert!(
            form.model.controls[0]
                .list
                .as_ref()
                .unwrap()
                .items
                .is_empty()
        );
    }

    #[test]
    fn toggles_publish_the_new_value_to_change_and_click_handlers() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let runner = WorkbookMacro::load(
            r#"
Option Explicit
Private Sub LockChoices()
    Check1.Locked = True
    Toggle1.Locked = Check1.Locked
    Option2.Locked = True
End Sub
Private Sub UnlockChoices()
    Check1.Locked = False
    Toggle1.Locked = False
    Option2.Locked = False
End Sub
Private Sub Check1_Change()
    Application.EnableEvents = False
    If IsNull(Check1.Value) Then
        Range("A1") = "Null"
    Else
        Range("A1") = Check1.Value
    End If
    Toggle1.Value = Check1.Value
End Sub
Private Sub Check1_Click()
    Range("B1") = Me.Toggle1.Value
    Range("D1") = Application.EnableEvents
End Sub
Private Sub Toggle1_Click()
    Range("C1") = Toggle1.Value
End Sub
Private Sub Option2_Click()
    Range("A2") = Option1.Value
    Range("B2") = Option2.Value
    Range("C2") = Separate.Value
    Range("D2") = Option2.GroupName
End Sub
Private Sub Label1_Click()
    Range("E1") = Me.Label1.Caption
    Label1.Caption = "Clicked"
End Sub
Private Sub SetTripleState()
    Check1.TripleState = True
    Toggle1.TripleState = Check1.TripleState
    Check1.Value = False
End Sub
Private Sub AddToggles()
    Dim made As MSForms.Control
    Dim owner As MSForms.Frame
    Set made = Me.Controls.Add("Forms.CheckBox.1", "DynamicCheck")
    made.Name = "RenamedCheck"
    Set made = Me.Controls.Add("Forms.ToggleButton.1", "DynamicSwitch")
    made.TripleState = True
    Set made = Me.Controls.Add("Forms.OptionButton.1", "DynamicFirst")
    made.GroupName = "DynamicOptions"
    Set made = Me.Controls.Add("MSForms.OptionButton.1", "DynamicSecond")
    made.GroupName = "DynamicOptions"
    Set owner = Me.Controls.Add("Forms.Frame.1", "DynamicGroup")
    Set made = owner.Controls.Add("Forms.OptionButton.1", "DynamicNested")
    made.GroupName = "DynamicOptions"
End Sub
Private Sub DynamicCheck_Change()
    Range("D3") = "old name"
End Sub
Private Sub RenamedCheck_Change()
    Range("A3") = Me.Controls("RenamedCheck").Value
End Sub
Private Sub DynamicSwitch_Change()
    Range("B3") = IsNull(Me.Controls("DynamicSwitch").Value)
End Sub
Private Sub DynamicSecond_Click()
    Range("C3") = Me.Controls("DynamicFirst").Value
End Sub
Private Sub AddImage()
    Dim pic As MSForms.Image
    Set pic = Me.Controls.Add("Forms.Image.1", "RuntimePicture")
    Me.PictureAlignment = fmPictureAlignmentBottomRight
    Me.PictureSizeMode = fmPictureSizeModeZoom
    Me.PictureTiling = True
    Set Me.Picture = LoadPicture()
    Set pic.Picture = Me.Picture
    Set Me.Picture = Nothing
    Range("C4") = Me.PictureAlignment
    Range("D4") = Me.PictureSizeMode
    Range("E4") = Me.PictureTiling
    Range("F4") = Me.Picture Is Nothing
    Range("G4") = pic.Picture Is Nothing
    Range("A4") = pic.PictureAlignment
    pic.PictureSizeMode = fmPictureSizeModeZoom
    pic.BackColor = RGB(51, 102, 153)
    pic.Move Left:=2, Top:=4
End Sub
Private Sub RuntimePicture_Click()
    Range("B4") = Me.Controls("RuntimePicture").PictureSizeMode
End Sub
"#,
        )
        .unwrap();
        let control = |name: &str, kind| RuntimeControl {
            state: crate::vba_host::FormControlState::DesignTime,
            editing: Default::default(),
            tab_index: -1,
            tab_stop: false,
            parent: None,
            name: name.into(),
            kind,
            caption: name.into(),
            value: "0".into(),
            triple_state: false,
            group: String::new(),
            tag: String::new(),
            tooltip: String::new(),
            list: None,
            picture: None,
            tabs: None,
            width: 50.,
            height: 18.,
            left: 0.,
            top: 0.,
            visible: true,
            enabled: true,
        };
        let mut form = LiveForm {
            model: RuntimeForm {
                font: None,
                tag: String::new(),
                name: "Probe".into(),
                caption: "Probe".into(),
                width: 100.,
                height: 100.,
                controls: vec![
                    control("Check1", ControlKind::CheckBox),
                    control("Toggle1", ControlKind::ToggleButton),
                    control("Option1", ControlKind::OptionButton),
                    control("Option2", ControlKind::OptionButton),
                    RuntimeControl {
                        editing: Default::default(),
                        tab_index: -1,
                        tab_stop: false,
                        group: "Other".into(),
                        ..control("Separate", ControlKind::OptionButton)
                    },
                    control("Label1", ControlKind::Label),
                ],
                close_requested: false,
                visibility: Default::default(),
                abrupt_end: false,
                return_integer: None,
                focus: Default::default(),
            },
            runner,
            worksheet,
            inputs: Vec::new(),
            scrollbars: Vec::new(),
            step_repeat: None,
            scroll_drag: None,
            _subscriptions: Vec::new(),
            message: String::new(),
            combo_edit: None,
            workbook_events_enabled: true,
            pointer_capture: None,
            control_focus: Vec::new(),
            command_release: None,
        };
        let mut options = form.model.clone();
        options.controls[4].group = "GROUP".into();
        options.controls[2].group = "group".into();
        options.controls[3].group = "Group".into();
        for (index, tab) in [(2, 1), (3, 3), (4, 2)] { options.controls[index].tab_index = tab; }
        assert_eq!(ControlAction::option_target(&options, 2, true), Some(4));
        assert_eq!(ControlAction::option_target(&options, 2, false), Some(3));
        options.controls[4].enabled = false;
        assert_eq!(ControlAction::option_target(&options, 2, true), Some(3));
        options.controls[3].parent = Some(1);
        assert_eq!(ControlAction::option_target(&options, 2, true), None);
        options.controls[3].parent = None;
        options.controls[3].visible = false;
        assert_eq!(ControlAction::option_target(&options, 2, false), None);
        form.event(&mut document, "LockChoices", &mut None).unwrap();
        for index in [0, 1, 3] {
            let before = form.model.controls[index].selected();
            assert!(form.model.controls[index].editing.locked);
            form.control_action(&mut document, index, ControlAction::Click, &mut None).unwrap();
            assert_eq!(form.model.controls[index].selected(), before);
        }
        form.event(&mut document, "UnlockChoices", &mut None).unwrap();
        assert!(
            !form
                .control_action(&mut document, 0, ControlAction::Click, &mut None)
                .unwrap()
        );
        assert_eq!(form.model.controls[0].selected(), Some(true));
        assert_eq!(form.model.controls[1].selected(), Some(true));
        assert!(
            !form
                .control_action(&mut document, 1, ControlAction::Click, &mut None)
                .unwrap()
        );
        form.model.select_control(2, Some(true));
        form.model.select_control(4, Some(true));
        assert!(
            !form
                .control_action(&mut document, 3, ControlAction::Click, &mut None)
                .unwrap()
        );
        let undo_steps = document.undo_len();
        assert!(
            !form
                .control_action(&mut document, 3, ControlAction::Click, &mut None)
                .unwrap()
        );
        assert_eq!(document.undo_len(), undo_steps);
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(sheet.cell(0, 0).unwrap().value, CellValue::Bool(true));
        assert_eq!(sheet.cell(0, 1).unwrap().value, CellValue::Bool(true));
        assert_eq!(sheet.cell(0, 2).unwrap().value, CellValue::Bool(false));
        assert_eq!(sheet.cell(0, 3).unwrap().value, CellValue::Bool(false));
        assert_eq!(sheet.cell(1, 0).unwrap().value, CellValue::Bool(false));
        assert_eq!(sheet.cell(1, 1).unwrap().value, CellValue::Bool(true));
        assert_eq!(sheet.cell(1, 2).unwrap().value, CellValue::Bool(true));
        assert!(sheet.cell(1, 3).is_none_or(|cell| cell.value.is_empty()));
        assert!(!form.workbook_events_enabled);
        let option_keys = super::selection_keys(&form.model.controls[3]).unwrap();
        let key = |name| gpui_kit::Keystroke::parse(name).unwrap();
        assert!(option_keys.action(&key("ctrl-left")).is_none());
        for (origin, direction, target) in [(3, "left", 2), (2, "down", 3), (3, "right", 2), (2, "up", 3)] {
            let action = option_keys.action(&key(direction)).unwrap();
            form.control_action(&mut document, origin, action, &mut None).unwrap();
            assert_eq!(form.model.controls[target].selected(), Some(true));
            assert_eq!(form.model.controls[origin].selected(), Some(false));
            assert_eq!(form.model.controls[4].selected(), Some(true));
        }
        form.event(&mut document, "SetTripleState", &mut None)
            .unwrap();
        assert!(form.model.controls[0].triple_state && form.model.controls[1].triple_state);
        for expected in [Some(true), None] {
            form.control_action(&mut document, 0, ControlAction::Click, &mut None)
                .unwrap();
            assert_eq!(form.model.controls[0].selected(), expected);
        }
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(
            sheet.cell(0, 0).unwrap().value,
            CellValue::Text("Null".into())
        );
        assert_eq!(sheet.cell(0, 1).unwrap().value, CellValue::Bool(true));
        assert_eq!(form.model.controls[1].selected(), None);
        form.control_action(&mut document, 1, ControlAction::Click, &mut None)
            .unwrap();
        assert_eq!(form.model.controls[1].selected(), Some(false));
        form.control_action(&mut document, 0, ControlAction::Click, &mut None)
            .unwrap();
        assert_eq!(form.model.controls[0].selected(), Some(false));
        form.control_action(&mut document, 5, ControlAction::Click, &mut None)
            .unwrap();
        assert_eq!(form.model.controls[5].caption, "Clicked");
        form.model.controls[5].enabled = false;
        form.control_action(&mut document, 5, ControlAction::Click, &mut None)
            .unwrap();
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(
            sheet.cell(0, 4).unwrap().value,
            CellValue::Text("Label1".into())
        );
        let start = form.model.controls.len();
        form.event(&mut document, "AddToggles", &mut None).unwrap();
        let (check, toggle, first, second, frame, nested) =
            (start, start + 1, start + 2, start + 3, start + 4, start + 5);
        assert_eq!(form.model.controls[nested].parent, Some(frame));
        assert_eq!(form.tab_target(None, false), Some(check));
        for index in [check, toggle, first, second, nested] {
            assert_eq!(form.model.controls[index].selected(), Some(false));
        }
        for index in [check, toggle, toggle, first, nested, second] {
            form.control_action(&mut document, index, ControlAction::Click, &mut None)
                .unwrap();
        }
        assert_eq!(form.model.controls[check].selected(), Some(true));
        assert_eq!(form.model.controls[toggle].selected(), None);
        assert_eq!(form.model.controls[first].selected(), Some(false));
        assert_eq!(form.model.controls[second].selected(), Some(true));
        assert_eq!(form.model.controls[nested].selected(), Some(true));
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        for (column, value) in [true, true, false].into_iter().enumerate() {
            assert_eq!(
                sheet.cell(2, column as u32).unwrap().value,
                CellValue::Bool(value)
            );
        }
        assert!(sheet.cell(2, 3).is_none_or(|cell| cell.value.is_empty()));
        form.event(&mut document, "AddImage", &mut None).unwrap();
        let index = form.model.controls.len() - 1;
        let control = &form.model.controls[index];
        assert!(control.kind == ControlKind::Image);
        assert!(!control.tab_stop);
        assert_eq!(
            (control.left, control.top, control.width, control.height),
            (2., 4., 72., 72.)
        );
        let picture = control.picture.as_ref().unwrap();
        assert!(picture.raster.is_none());
        assert!(picture.opaque && picture.bordered);
        assert_eq!(
            crate::vba_host::form_color_rgb(picture.back_color),
            Some(0x336699)
        );
        form.control_action(&mut document, index, ControlAction::Click, &mut None)
            .unwrap();
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(sheet.cell(3, 0).unwrap().value, CellValue::Number(2.));
        assert_eq!(sheet.cell(3, 2).unwrap().value, CellValue::Number(4.));
        assert_eq!(sheet.cell(3, 3).unwrap().value, CellValue::Number(3.));
        assert_eq!(sheet.cell(3, 4).unwrap().value, CellValue::Bool(true));
        assert_eq!(sheet.cell(3, 5).unwrap().value, CellValue::Bool(true));
        assert_eq!(sheet.cell(3, 6).unwrap().value, CellValue::Bool(false));
        assert_eq!(sheet.cell(3, 1).unwrap().value, CellValue::Number(3.));
    }
    #[test]
    fn vba_caption_accelerator_focuses_the_next_tab_stop_or_dispatches_button_click() {
        use super::super::form::{FormDesign, NewControl};
        use gpui_kit::{Keystroke, Modifiers};

        let mut bytes = vec![0, 4, 4, 0];
        bytes.extend([0; 14]);
        let mut objects = Vec::new();
        for control in [NewControl::CommandButton, NewControl::Label, NewControl::TextBox, NewControl::CheckBox] {
            (bytes, objects) = FormDesign::read(bytes).unwrap().append_control(&objects, control).unwrap();
        }
        let model = FormDesign::read(bytes).unwrap().instantiate("Probe", &objects).unwrap();
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let runner = WorkbookMacro::load(r#"
Option Explicit
Private Sub Prepare()
    Dim button As MSForms.CommandButton, caption As MSForms.Label
    Set button = Me.CommandButton1
    Set caption = Me.Label1
    Range("D1") = False
    Me.CheckBox1.ControlSource = "D1"
    Me.CheckBox1.Accelerator = "X"
    button.Accelerator = "Go"
    button.TakeFocusOnClick = False
    caption.Accelerator = "Étage"
    button.TabIndex = 0
    caption.TabIndex = 1
    Me.TextBox1.TabIndex = 2
    Range("A1") = button.Accelerator & caption.Accelerator
End Sub
Private Sub CheckBox1_Click()
    Range("C1") = Me.CheckBox1.Value
End Sub
Private Sub CommandButton1_Click()
    Range("B1") = Me.ActiveControl.Name
End Sub
"#).unwrap();
        let mut form = LiveForm {
            model,
            runner,
            worksheet,
            inputs: Vec::new(),
            scrollbars: Vec::new(),
            step_repeat: None,
            scroll_drag: None,
            _subscriptions: Vec::new(),
            message: String::new(),
            combo_edit: None,
            workbook_events_enabled: true,
            pointer_capture: None,
            control_focus: Vec::new(),
            command_release: None,
        };
        let key = |letter: &str| Keystroke {
            key: letter.into(),
            key_char: None,
            modifiers: Modifiers { alt: true, ..Default::default() },
        };
        form.event(&mut document, "Prepare", &mut None).unwrap();
        let (input, action) = super::form_accelerator_action(&form.model, &key("é")).unwrap();
        assert_eq!(form.model.controls[input].name, "TextBox1");
        form.control_action(&mut document, input, action, &mut None).unwrap();
        assert_eq!(form.model.take_requested_focus(), Some(input));
        let (button, action) = super::form_accelerator_action(&form.model, &key("g")).unwrap();
        form.control_action(&mut document, button, action, &mut None).unwrap();
        assert_eq!(form.model.take_requested_focus(), Some(button));
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(sheet.cell(0, 0).unwrap().value, CellValue::Text("GÉ".into()));
        assert_eq!(sheet.cell(0, 1).unwrap().value, CellValue::Text("CommandButton1".into()));
        let (check, action) = super::form_accelerator_action(&form.model, &key("x")).unwrap();
        form.control_action(&mut document, check, action, &mut None).unwrap();
        assert_eq!(form.model.take_requested_focus(), Some(check));
        let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
        assert_eq!(sheet.cell(0, 2).unwrap().value, CellValue::Bool(true));
        assert_eq!(sheet.cell(0, 3).unwrap().value, CellValue::Bool(true));
        form.model.controls[button].enabled = false;
        assert!(super::form_accelerator_action(&form.model, &key("g")).is_none());
    }

    #[test]
    fn tab_accelerator_underlines_one_visible_character_without_changing_caption() {
        let caption = "前Étage É";
        let range = super::tab_accelerator_range(caption, "étage").unwrap();
        assert_eq!(&caption[range.clone()], "É");
        assert_eq!(range.start, "前".len());
        assert!(super::tab_accelerator_range(caption, "x").is_none());
        assert!(super::tab_accelerator_range(caption, "").is_none());
        assert!(super::tab_accelerator_range(caption, "\n").is_none());
    }

    #[test]
    fn tabstrip_dispatches_new_tab_events_and_checks_index_and_flags() {
        use crate::vba_host::{FormTab, FormTabStrip};
        use gpui_kit::{Keystroke, Modifiers};
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let runner = WorkbookMacro::load(
            r#"
Option Explicit
Private Sub TabStrip1_Change()
    Range("A1") = Range("A1").Value2 & "change" & TabStrip1.Value & " "
End Sub
Private Sub TabStrip1_Click(ByVal Index As Long)
    Range("A1") = Range("A1").Value2 & "click" & Index & " "
End Sub
Private Sub SelectFirst()
    Dim strip As MSForms.TabStrip
    Set strip = Me.TabStrip1
    strip.Value = 0
    On Error Resume Next
    strip.Value = 3
    Range("B1") = Err.Number
End Sub
Private Sub LayoutTabs()
    Dim direction As MSForms.fmTabOrientation
    direction = fmTabOrientationRight
    Me.TabStrip1.TabOrientation = direction
    Me.TabStrip1.Style = fmTabStyleNone
    Me.TabStrip1.MultiRow = True
    Me.TabStrip1.TabFixedWidth = 22.5
    Me.TabStrip1.TabFixedHeight = 4
    Range("A3") = VarType(Me.TabStrip1.TabFixedWidth)
    On Error Resume Next
    Me.TabStrip1.Style = 3
    Range("B3") = Err.Number
    Err.Clear
    Me.TabStrip1.TabFixedHeight = 2
    Range("C3") = Err.Number
    Range("D3") = Me.TabStrip1.TabFixedHeight
    Me.TabStrip1.TabFixedHeight = 0
End Sub

Private Sub InspectTabs()
    Dim strip As MSForms.TabStrip, selected As MSForms.Tab, item As MSForms.Tab
    Dim group As MSForms.Tabs
    Set strip = Me.TabStrip1
    Set group = strip.Tabs
    Set selected = strip.SelectedItem
    Set item = group("first")
    Range("C1") = (selected Is item) And (strip.First Is item) And (group.Count = 3)
    item.Index = 1
    item.Caption = "Renamed"
    item.ControlTipText = "Detail"
    Range("D1") = strip.Tabs.Item(Index:=1).Caption & ":" & strip.SelectedItem.ControlTipText & ":" & item.Index & ":" & strip.Value
    Range("G1") = strip.SelectedItem.Tooltip
    item.ControlTipText = ""
    Range("H1") = Len(item.ControlTipText)
    item.Accelerator = "Second"
    Range("I1") = item.Accelerator
    For Each item In group
        Range("E1") = Range("E1").Value2 & item.Name
    Next
End Sub
Private Sub EditTabs()
    Dim strip As MSForms.TabStrip, added As MSForms.Tab, later As MSForms.Tab
    Set strip = Me.TabStrip1
    Set added = strip.Tabs.Add(Index:=0, Caption:="New")
    added.Name = "Added"
    Range("A2") = strip.Tabs.Count & ":" & strip.Tabs("Added").Caption & ":" & strip.SelectedItem.Name
    strip.Remove CollectionIndex:="Added"
    Set later = strip.Add("Later", "After", 0)
    Range("B2") = (added Is later)
    On Error Resume Next
    Range("C2") = added.Caption
    Range("C2") = Err.Number
    Err.Clear
    strip.Tabs.Add Name:="Later"
    Range("D2") = Err.Number
    strip.Tabs.Clear
    Range("E2") = strip.Value & ":" & strip.Tabs.Count
End Sub
Private Sub InjectCommandButton()
    Dim button As MSForms.CommandButton
    Set button = Me.Controls.Add("Forms.CommandButton.1", "ContinueButton")
    button.Default = True
    button.Caption = "Continue"
    button.Move Left:=10, Top:=20
End Sub
Private Sub ContinueButton_Click()
    Dim added As MSForms.TextBox
    Range("A4") = "Dynamic click"
    Set added = Me.Controls.Add("Forms.TextBox.1", "Notes")
    added.Move Left:=10, Top:=42
    added.Text = "seed text"
End Sub
Private Sub Notes_Change()
    Range("B4") = Me.Controls("Notes").Text
End Sub
Private Sub InjectLists()
    Dim choices As MSForms.ListBox
    Dim combo As MSForms.ComboBox
    Set choices = Me.Controls.Add("Forms.ListBox.1", "Choices")
    choices.AddItem "Alpha"
    choices.AddItem "Beta"
    Set combo = Me.Controls.Add("MSForms.ComboBox.1", "ChoiceCombo")
    combo.AddItem "Suggested"
    Range("A5") = choices.ListCount & "|" & combo.ListCount
End Sub
Private Sub Choices_Change()
    Range("B5") = Me.Controls("Choices").Value
End Sub
Private Sub ChoiceCombo_Change()
    Range("C5") = Me.Controls("ChoiceCombo").Text
End Sub
Private Sub InjectRefEdit()
    Dim picker As Object
    Set picker = Me.Controls.Add("RefEdit.Ctrl", "RangePicker")
    Range("A6") = TypeName(picker)
    Range("D1") = "A2:A3"
    picker.ControlSource = "D1"
    Range("E1") = picker.Value
    On Error Resume Next
    Range("E2") = picker.ControlSource
    Range("E3") = Err.Number
    On Error GoTo 0
    picker.Text = "A2:A4"
    Range("E4") = Range("D1").Value2
    Range("E5") = picker.Text
    picker.ControlSource = ""
    picker.Value = "$A$1"
End Sub
Private Sub RangePicker_Change()
    Range("B6") = Me.Controls("RangePicker").Text
End Sub
"#,
        )
        .unwrap();
        let mut form = LiveForm {
            model: RuntimeForm {
                font: None,
                tag: String::new(),
                name: "Probe".into(),
                caption: "Probe".into(),
                width: 140.,
                height: 80.,
                controls: vec![RuntimeControl {
                    state: crate::vba_host::FormControlState::DesignTime,
                    editing: Default::default(),
                    tab_index: -1,
                    tab_stop: false,
                    parent: None,
                    name: "TabStrip1".into(),
                    kind: ControlKind::TabStrip,
                    caption: String::new(),
                    value: String::new(),
                    triple_state: false,
                    group: String::new(),
                    tag: String::new(),
                    tooltip: String::new(),
                    list: None,
                    picture: None,
                    tabs: Some(FormTabStrip {
                        items: ["First", "Second", "Disabled"]
                            .into_iter()
                            .enumerate()
                            .map(|(index, caption)| FormTab {
                                id: index as u32,
                                created_at_runtime: false,
                                name: caption.into(),
                                caption: caption.into(),
                                tooltip: String::new(),
                                tag: String::new(),
                                accelerator: ["F", "S", "X"][index].into(),
                                page: None,
                                transition_effect: 0,
                                transition_period: 0,
                                enabled: index < 2,
                                visible: true,
                            })
                            .collect(),
                        selected: 0,
                        next_id: 3,
                        orientation: 0,
                        multi_row: false,
                        style: 0,
                        fixed_width: 0.,
                        fixed_height: 0.,
                    }),
                    width: 120.,
                    height: 60.,
                    left: 0.,
                    top: 0.,
                    visible: true,
                    enabled: true,
                }],
                close_requested: false,
                visibility: Default::default(),
                abrupt_end: false,
                return_integer: None,
                focus: Default::default(),
            },
            runner,
            worksheet,
            inputs: Vec::new(),
            scrollbars: Vec::new(),
            step_repeat: None,
            scroll_drag: None,
            _subscriptions: Vec::new(),
            message: String::new(),
            combo_edit: None,
            workbook_events_enabled: true,
            pointer_capture: None,
            control_focus: Vec::new(),
            command_release: None,
        };
        let shortcut = |key: &str| Keystroke {
            key: key.into(),
            key_char: None,
            modifiers: Modifiers {
                alt: true,
                ..Default::default()
            },
        };
        assert_eq!(super::tab_accelerator_target(&form.model, &shortcut("x")), None);
        assert_eq!(super::tab_accelerator_target(&form.model, &shortcut("enter")), None);
        let mut blocked = shortcut("s");
        blocked.modifiers.control = true;
        assert_eq!(super::tab_accelerator_target(&form.model, &blocked), None);
        let (strip, row) = super::tab_accelerator_target(&form.model, &shortcut("s")).unwrap();
        assert_eq!((strip, row), (0, 1));
        let keys = super::selection_keys(&form.model.controls[strip]).unwrap();
        let navigate = |name: &str, control: bool| {
            let mut key = shortcut(name);
            key.modifiers.alt = false;
            key.modifiers.control = control;
            keys.action(&key)
        };
        assert!(navigate("pagedown", false).is_none());
        assert!(navigate("right", true).is_none());
        let mut blocked = navigate("right", false).unwrap();
        form.model.controls[strip].tabs.as_mut().unwrap().items[1].visible = false;
        assert!(!blocked.resolve_shortcut(&mut form.model, strip));
        form.model.controls[strip].tabs.as_mut().unwrap().items[1].visible = true;
        for name in ["right", "end", "pagedown"] {
            let mut action = navigate(name, name == "pagedown").unwrap();
            assert!(action.resolve_shortcut(&mut form.model, strip));
            assert!(matches!(action, ControlAction::SelectTab { row: 1, .. }));
        }
        form.control_action(
            &mut document,
            strip,
            ControlAction::SelectTab { row, focus: true },
            &mut None,
        )
        .unwrap();
        for name in ["left", "home", "pageup"] {
            let mut action = navigate(name, name == "pageup").unwrap();
            assert!(action.resolve_shortcut(&mut form.model, strip));
            assert!(matches!(action, ControlAction::SelectTab { row: 0, .. }));
        }
        for row in [1, 2] {
            form.control_action(
                &mut document,
                0,
                ControlAction::SelectTab { row, focus: false },
                &mut None,
            )
            .unwrap();
        }
        form.event(&mut document, "SelectFirst", &mut None).unwrap();
        form.event(&mut document, "InspectTabs", &mut None).unwrap();
        form.event(&mut document, "LayoutTabs", &mut None).unwrap();
        assert_eq!(super::tab_accelerator_target(&form.model, &shortcut("s")), None);
        let tabs = form.model.controls[0].tabs.as_ref().unwrap();
        assert_eq!((tabs.orientation, tabs.style, tabs.multi_row), (3, 2, true));
        assert_eq!((tabs.fixed_width, tabs.fixed_height), (22.5, 0.));

        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(
            sheet.cell(0, 0).unwrap().value,
            CellValue::Text("change1 click1 change0 ".into())
        );
        assert_eq!(sheet.cell(0, 1).unwrap().value, CellValue::Number(380.));
        assert_eq!(sheet.cell(0, 2).unwrap().value, CellValue::Bool(true));
        assert_eq!(
            sheet.cell(0, 3).unwrap().value,
            CellValue::Text("Renamed:Detail:1:1".into())
        );
        assert_eq!(
            sheet.cell(0, 4).unwrap().value,
            CellValue::Text("SecondFirstDisabled".into())
        );
        assert_eq!(
            sheet.cell(0, 6).unwrap().value,
            CellValue::Text("Detail".into())
        );
        assert_eq!(sheet.cell(0, 7).unwrap().value, CellValue::Number(0.));
        assert_eq!(sheet.cell(0, 8).unwrap().value, CellValue::Text("S".into()));
        assert!(tabs.items[1].tooltip.is_empty());
        for (col, number) in [4., 380., 380., 4.].into_iter().enumerate() {
            assert_eq!(
                sheet.cell(2, col as u32).unwrap().value,
                CellValue::Number(number)
            );
        }
        form.event(&mut document, "EditTabs", &mut None).unwrap();
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(
            sheet.cell(1, 0).unwrap().value,
            CellValue::Text("4:New:First".into())
        );
        assert_eq!(sheet.cell(1, 1).unwrap().value, CellValue::Bool(false));
        assert_eq!(sheet.cell(1, 2).unwrap().value, CellValue::Number(9.));
        assert_eq!(sheet.cell(1, 3).unwrap().value, CellValue::Number(380.));
        assert_eq!(
            sheet.cell(1, 4).unwrap().value,
            CellValue::Text("-1:0".into())
        );
        form.event(&mut document, "InjectCommandButton", &mut None)
            .unwrap();
        let button = form.command_for_key("enter", None).unwrap();
        assert_eq!(form.tab_target(None, false), Some(button));
        let control = &form.model.controls[button];
        assert_eq!(
            (&*control.caption, control.left, control.top),
            ("Continue", 10., 20.)
        );
        form.control_action(&mut document, button, ControlAction::Click, &mut None)
            .unwrap();
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(
            sheet.cell(3, 0).unwrap().value,
            CellValue::Text("Dynamic click".into())
        );
        assert_eq!(
            sheet.cell(3, 1).unwrap().value,
            CellValue::Text("seed text".into())
        );
        let textbox = form.tab_target(Some(button), false).unwrap();
        let control = &form.model.controls[textbox];
        assert!(control.kind == ControlKind::TextBox);
        assert_eq!(
            (&*control.name, control.left, control.top),
            ("Notes", 10., 42.)
        );
        assert_eq!(control.input_text().as_deref(), Some("seed text"));
        form.control_action(
            &mut document,
            textbox,
            ControlAction::Text("入力した内容".into()),
            &mut None,
        )
        .unwrap();
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(
            sheet.cell(3, 1).unwrap().value,
            CellValue::Text("入力した内容".into())
        );
        form.event(&mut document, "InjectLists", &mut None).unwrap();
        let choices = form.tab_target(Some(textbox), false).unwrap();
        let combo = form.tab_target(Some(choices), false).unwrap();
        assert!(form.model.controls[choices].kind == ControlKind::ListBox);
        assert_eq!(form.model.controls[combo].input_text().as_deref(), Some(""));
        form.control_action(
            &mut document,
            choices,
            ControlAction::SelectListRow(1, ListSelectionGesture::Select),
            &mut None,
        )
        .unwrap();
        form.control_action(
            &mut document,
            combo,
            ControlAction::Text("自由入力".into()),
            &mut None,
        )
        .unwrap();
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        for (column, value) in ["2|1", "Beta", "自由入力"].into_iter().enumerate() {
            assert_eq!(
                sheet.cell(4, column as u32).unwrap().value,
                CellValue::Text(value.into())
            );
        }
        form.event(&mut document, "InjectRefEdit", &mut None).unwrap();
        let picker = form.tab_target(Some(combo), false).unwrap();
        let control = &form.model.controls[picker];
        assert!(control.kind == ControlKind::RefEdit);
        assert_eq!(control.input_text().as_deref(), Some("$A$1"));
        form.control_action(
            &mut document,
            picker,
            ControlAction::Text("$B$2:$C$3".into()),
            &mut None,
        )
        .unwrap();
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(sheet.cell(0, 4).unwrap().text, "A2:A3");
        assert_eq!(sheet.cell(2, 4).unwrap().value, CellValue::Number(-2147352573.));
        assert_eq!(sheet.cell(3, 4).unwrap().text, "A2:A3");
        assert_eq!(sheet.cell(4, 4).unwrap().text, "A2:A4");
        assert_eq!(sheet.cell(5, 0).unwrap().text, "RefEdit");
        assert_eq!(sheet.cell(5, 1).unwrap().text, "$B$2:$C$3");
    }

    #[test]
    fn form_previews_honor_unload_during_initialization_before_activation() {
        let source = r#"
Private Sub UserForm_Initialize()
    Range("A1") = "Initialize"
    If Me.Caption = "End" Then End
    Unload Me
End Sub
Private Sub UserForm_QueryClose(ByRef Cancel As Integer, ByVal CloseMode As Integer)
    Range("B1") = CloseMode
    If Me.Caption = "Cancel" Then Cancel = 1
End Sub
Private Sub UserForm_Activate()
    Range("C1") = "Activate"
End Sub
Private Sub UserForm_Terminate()
    Range("D1") = "Terminate"
End Sub
"#;
        for (caption, closed, queried, activated, terminated) in [
            ("Unload", true, true, false, true),
            ("Cancel", false, true, true, false),
            ("End", true, false, false, false),
        ] {
            let mut document = Document::new(blank(Kind::Workbook));
            let worksheet = document.presentation().slides[0].id;
            let mut form = LiveForm {
                model: RuntimeForm {
                    font: None,
                    tag: String::new(),
                    name: "Probe".into(),
                    caption: caption.into(),
                    width: 100.,
                    height: 100.,
                    controls: Vec::new(),
                    close_requested: false,
                    visibility: Default::default(),
                    abrupt_end: false,
                    return_integer: None,
                    focus: Default::default(),
                },
                runner: WorkbookMacro::load(source).unwrap(),
                worksheet,
                inputs: Vec::new(),
                scrollbars: Vec::new(),
                step_repeat: None,
                scroll_drag: None,
                _subscriptions: Vec::new(),
                message: String::new(),
                combo_edit: None,
                workbook_events_enabled: true,
                pointer_capture: None,
                control_focus: Vec::new(),
                command_release: None,
            };
            assert_eq!(form.show(&mut document, &mut None).unwrap(), closed);
            let sheet = sheet_of_slide(&document.presentation().slides[0]).unwrap();
            assert_eq!(
                sheet.cell(0, 0).unwrap().value,
                CellValue::Text("Initialize".into())
            );
            assert_eq!(
                sheet.cell(0, 1).map(|cell| &cell.value),
                queried.then_some(&CellValue::Number(1.0))
            );
            assert_eq!(sheet.cell(0, 2).is_some(), activated);
            assert_eq!(sheet.cell(0, 3).is_some(), terminated);
        }
    }

    #[test]
    fn form_query_close_routes_cell_events_and_preserves_its_byref_cancel() {
        use ibis_doc_model::{CellValue, Document, sheet_calc::sheet_of_slide};
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let handler = WorkbookMacro::load(
            r#"
Private Sub Worksheet_Change(ByVal Target As Range)
    If Target.Address <> "$A$1" Then Exit Sub
    Application.EnableEvents = False
    Me.Range("B1") = 1
    Application.EnableEvents = True
End Sub
"#,
        )
        .unwrap();
        let runner = WorkbookMacro::load(
            r#"
Private Sub UserForm_QueryClose(ByRef Cancel As Integer, ByVal CloseMode As Integer)
    Range("A1") = CloseMode
    Cancel = Range("B1").Value2
    Me.Caption = "Kept open"
End Sub
Private Sub CutOff()
    Range("A1") = 2
    End
    Range("A1") = 3
End Sub
Private Sub UserForm_Terminate()
    Range("C1") = "unexpected terminate"
End Sub
"#,
        )
        .unwrap();
        let mut events = Some(Box::new(super::WorkbookEvents {
            enabled: true,
            scheduler: None,
            grid_selection_before: None,
            runtime: crate::vba_host::WorkbookEventRuntime::default(),
            sheets: [(worksheet, handler)].into(),
            workbook: None,
        }));
        let mut form = LiveForm {
            model: RuntimeForm {
                font: None,
                tag: String::new(),
                name: "Probe".into(),
                caption: "Probe".into(),
                width: 100.,
                height: 100.,
                controls: Vec::new(),
                close_requested: true,
                visibility: Default::default(),
                abrupt_end: false,
                return_integer: None,
                focus: Default::default(),
            },
            runner,
            worksheet,
            inputs: Vec::new(),
            scrollbars: Vec::new(),
            step_repeat: None,
            scroll_drag: None,
            _subscriptions: Vec::new(),
            message: String::new(),
            combo_edit: None,
            workbook_events_enabled: true,
            pointer_capture: None,
            control_focus: Vec::new(),
            command_release: None,
        };
        assert!(!form.close(&mut document, 1, &mut events).unwrap());
        assert_eq!(form.model.caption, "Kept open");
        assert!(!form.model.close_requested);
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(sheet.cell(0, 1).unwrap().value, CellValue::Number(1.));
        assert_eq!(document.undo_len(), 1);

        form.event(&mut document, "CutOff", &mut events).unwrap();
        assert!(form.model.close_requested);
        assert!(form.close(&mut document, 1, &mut events).unwrap());
        let sheet = sheet_of_slide(document.presentation().slide(worksheet).unwrap()).unwrap();
        assert_eq!(sheet.cell(0, 0).unwrap().value, CellValue::Number(2.));
        assert!(sheet.cell(0, 2).is_none());
        assert_eq!(document.undo_len(), 2);
    }
}

// Native windows require a dedicated desktop and an isolated test process.
#[cfg(all(windows, test, feature = "vba-native-focus"))]
#[path = "live_form_native.rs"]
mod native_focus;
