// SPDX-License-Identifier: AGPL-3.0-only

use ibis_vba::{HostError, HostEvent, ObjectHandle, Value};

use super::{
    CONTROL_HANDLE_MASK, CommandKeys, ControlKind, FormControlState, FormPicture, FormTab,
    FormTabStrip, ListBox, NumericControl, RuntimeControl, RuntimeForm, WorksheetHost,
    address_flag,
};

impl ControlKind {
    pub(crate) fn creation_spec(prog_id: &str) -> Option<(Self, &'static str, f64, f64)> {
        Some(match prog_id.to_ascii_lowercase().as_str() {
            "forms.label.1" | "msforms.label.1" => (ControlKind::Label, "Label", 72., 18.),
            "forms.frame.1" | "msforms.frame.1" => (ControlKind::Frame, "Frame", 144., 90.),
            "forms.textbox.1" | "msforms.textbox.1" => (ControlKind::TextBox, "TextBox", 72., 18.),
            "refedit.ctrl" => (ControlKind::RefEdit, "RefEdit", 108., 18.),
            "forms.image.1" | "msforms.image.1" => (ControlKind::Image, "Image", 72., 72.),
            "forms.tabstrip.1" | "msforms.tabstrip.1" => {
                (ControlKind::TabStrip, "TabStrip", 144., 90.)
            }
            "forms.multipage.1" | "msforms.multipage.1" => {
                (ControlKind::MultiPage, "MultiPage", 144., 90.)
            }
            "forms.scrollbar.1" | "msforms.scrollbar.1" => (
                ControlKind::Numeric(NumericControl::msforms_defaults(true)),
                "ScrollBar",
                18.,
                72.,
            ),
            "forms.spinbutton.1" | "msforms.spinbutton.1" => (
                ControlKind::Numeric(NumericControl::msforms_defaults(false)),
                "SpinButton",
                18.,
                36.,
            ),
            "forms.checkbox.1" | "msforms.checkbox.1" => {
                (ControlKind::CheckBox, "CheckBox", 72., 18.)
            }
            "forms.optionbutton.1" | "msforms.optionbutton.1" => {
                (ControlKind::OptionButton, "OptionButton", 72., 18.)
            }
            "forms.togglebutton.1" | "msforms.togglebutton.1" => {
                (ControlKind::ToggleButton, "ToggleButton", 72., 18.)
            }
            "forms.listbox.1" | "msforms.listbox.1" => (ControlKind::ListBox, "ListBox", 72., 54.),
            "forms.combobox.1" | "msforms.combobox.1" => (
                ControlKind::ComboBox { editable: true },
                "ComboBox",
                72.,
                18.,
            ),
            "forms.commandbutton.1" | "msforms.commandbutton.1" => (
                ControlKind::Button(CommandKeys::default()),
                "CommandButton",
                72.,
                18.,
            ),
            _ => return None,
        })
    }
}

impl WorksheetHost<'_> {
    pub(super) fn add_form_control(
        &mut self,
        parent: Option<usize>,
        arguments: &[Value],
    ) -> Result<Value, HostError> {
        if arguments.len() > 3 {
            return Err(HostError::new(
                450,
                "Controls.Add takes at most three arguments",
            ));
        }
        let prog_id = match arguments.first() {
            None | Some(Value::Missing) => {
                return Err(HostError::new(449, "Controls.Add requires ProgID"));
            }
            Some(Value::Text(value)) => value,
            _ => return Err(HostError::new(13, "Controls.Add ProgID must be text")),
        };
        let (kind, prefix, width, height) =
            ControlKind::creation_spec(prog_id).ok_or_else(|| {
                HostError::new(
                    429,
                    format!("Unsupported UserForm control ProgID: {prog_id}"),
                )
            })?;
        let visible = address_flag(arguments.get(2), true)?;
        let form = self
            .form
            .as_deref_mut()
            .ok_or_else(|| HostError::new(91, "The UserForm is unavailable"))?;
        let index = form.controls.len();
        let page_count = if kind == ControlKind::MultiPage { 2 } else { 0 };
        if index + page_count >= 1024 {
            return Err(HostError::new(28, "Too many UserForm controls"));
        }
        let name = match arguments.get(1) {
            Some(Value::Text(value)) if !value.is_empty() => {
                validate_control_name(value)
                    .map_err(|description| HostError::new(380, description))?;
                if name_in_use(form, value, None) {
                    return Err(HostError::new(
                        380,
                        "The UserForm control name is already in use",
                    ));
                }
                value.clone()
            }
            None | Some(Value::Missing | Value::Empty | Value::Text(_)) => (1..=index + 1)
                .map(|number| format!("{prefix}{number}"))
                .find(|name| !name_in_use(form, name, None))
                .expect("there are more candidate names than existing controls"),
            _ => return Err(HostError::new(13, "Controls.Add Name must be text")),
        };
        let value = Value::Object(ObjectHandle(CONTROL_HANDLE_MASK | index as u64));
        let (procedure, event_arguments) = control_event(form, parent, &value, "AddControl")?;
        let list = match kind {
            ControlKind::ListBox => Some(ListBox::default()),
            ControlKind::ComboBox { editable: true } => Some(ListBox::editable(String::new())),
            _ => None,
        };
        let tabs = match kind {
            ControlKind::MultiPage => Some(default_tabs("Page", Some(index + 1))),
            ControlKind::TabStrip => Some(default_tabs("Tab", None)),
            _ => None,
        };
        let pages = tabs
            .as_ref()
            .into_iter()
            .flat_map(|strip| &strip.items)
            .filter(|tab| tab.page.is_some())
            .map(|tab| RuntimeControl::page(index, tab, width, height))
            .collect::<Vec<_>>();
        let tab_stop = matches!(
            kind,
            ControlKind::Button(_)
                | ControlKind::TextBox
                | ControlKind::RefEdit
                | ControlKind::Numeric(_)
        ) || kind.toggles()
            || list.is_some()
            || tabs.is_some();
        let tab_index = if tab_stop {
            form.controls
                .iter()
                .enumerate()
                .filter(|(index, control)| {
                    control.parent == parent && form.contains_control(*index)
                })
                .map(|(_, control)| control.tab_index)
                .max()
                .unwrap_or(-1)
                .saturating_add(1)
        } else {
            -1
        };
        form.controls.push(RuntimeControl {
            state: FormControlState::Added,
            caption: if kind.exposes_caption() {
                name.clone()
            } else {
                String::new()
            },
            name,
            parent,
            kind,
            value: if matches!(kind, ControlKind::Numeric(_)) {
                "0".into()
            } else {
                String::new()
            },
            group: String::new(),
            tag: String::new(),
            tooltip: String::new(),
            list,
            picture: (kind == ControlKind::Image).then(FormPicture::default),
            tabs,
            triple_state: false,
            tab_index,
            tab_stop,
            editing: Default::default(),
            left: 0.,
            top: 0.,
            width,
            height,
            enabled: true,
            visible,
        });
        form.controls.extend(pages);
        self.pending_events.push(HostEvent {
            procedure,
            arguments: event_arguments,
            route: None,
            context: None,
        });
        Ok(value)
    }

    pub(super) fn rename_form_control(
        &mut self,
        index: usize,
        value: Value,
    ) -> Result<(), HostError> {
        let form = self.form.as_deref_mut().expect("a live control has a form");
        if form.controls[index].state != FormControlState::Added {
            return Err(HostError::new(
                382,
                "A design-time UserForm control cannot be renamed at run time",
            ));
        }
        let Value::Text(name) = value else {
            return Err(HostError::new(13, "UserForm control name must be text"));
        };
        validate_control_name(&name).map_err(|description| HostError::new(380, description))?;
        if name_in_use(form, &name, Some(index)) {
            return Err(HostError::new(
                380,
                "The UserForm control name is already in use",
            ));
        }
        form.controls[index].name = name;
        Ok(())
    }

    pub(super) fn remove_form_control(
        &mut self,
        parent: Option<usize>,
        arguments: &[Value],
    ) -> Result<Value, HostError> {
        let argument = match arguments {
            [] | [Value::Missing] => {
                return Err(HostError::new(
                    449,
                    "Controls.Remove requires CollectionIndex",
                ));
            }
            [argument] => argument,
            _ => return Err(HostError::new(450, "Controls.Remove takes one argument")),
        };
        let form = self
            .form
            .as_deref_mut()
            .expect("a live collection has a form");
        let index = Self::child_control_index(form, parent, argument)?;
        let control = &form.controls[index];
        if control.state != FormControlState::Added {
            return Err(HostError::new(
                5,
                "A design-time UserForm control cannot be removed at run time",
            ));
        }
        let event = removed_control_event(form, parent, index)?;
        let tab_index = control.tab_index;
        // Keep the slot so retained VBA handles cannot refer to a replacement control.
        form.controls[index].state = FormControlState::Detached;
        if tab_index >= 0 {
            for sibling in &mut form.controls {
                if sibling.parent == parent
                    && sibling.state != FormControlState::Detached
                    && sibling.tab_index > tab_index
                {
                    sibling.tab_index -= 1;
                }
            }
        }
        self.pending_events.push(event);
        Ok(Value::Empty)
    }

    pub(super) fn clear_form_controls(
        &mut self,
        parent: Option<usize>,
        arguments: &[Value],
    ) -> Result<Value, HostError> {
        if !arguments.is_empty() {
            return Err(HostError::new(450, "Controls.Clear takes no arguments"));
        }
        let form = self
            .form
            .as_deref_mut()
            .expect("a live collection has a form");
        let removed = form
            .child_controls(parent)
            .map(|(index, control)| {
                if control.state != FormControlState::Added {
                    return Err(HostError::new(
                        5,
                        "Controls.Clear cannot remove a design-time UserForm control",
                    ));
                }
                Ok((index, removed_control_event(form, parent, index)?))
            })
            .collect::<Result<Vec<_>, HostError>>()?;
        for (index, event) in removed {
            form.controls[index].state = FormControlState::Detached;
            self.pending_events.push(event);
        }
        Ok(Value::Empty)
    }
}

fn removed_control_event(
    form: &RuntimeForm,
    parent: Option<usize>,
    index: usize,
) -> Result<HostEvent, HostError> {
    let value = Value::Object(ObjectHandle(CONTROL_HANDLE_MASK | index as u64));
    let (procedure, arguments) = control_event(form, parent, &value, "RemoveControl")?;
    Ok(HostEvent {
        procedure,
        arguments,
        route: None,
        context: None,
    })
}

pub(super) fn detached_event_index(event: &HostEvent) -> Option<usize> {
    if event.route.is_none()
        && event.context.is_none()
        && event.procedure.ends_with("_RemoveControl")
        && let Some(Value::Object(handle)) = event.arguments.last()
    {
        usize::try_from(handle.0.checked_sub(CONTROL_HANDLE_MASK)?).ok()
    } else {
        None
    }
}

fn name_in_use(form: &RuntimeForm, name: &str, except: Option<usize>) -> bool {
    form.controls.iter().enumerate().any(|(index, control)| {
        Some(index) != except
            && control.name.eq_ignore_ascii_case(name)
            && form.contains_control(index)
    })
}

fn default_tabs(prefix: &str, first_page: Option<usize>) -> FormTabStrip {
    FormTabStrip {
        items: (0..2)
            .map(|index| {
                let name = format!("{prefix}{}", index + 1);
                FormTab {
                    id: index as u32,
                    created_at_runtime: true,
                    caption: name.clone(),
                    name,
                    tooltip: String::new(),
                    tag: String::new(),
                    accelerator: String::new(),
                    page: first_page.map(|first| first + index),
                    transition_effect: 0,
                    transition_period: 0,
                    enabled: true,
                    visible: true,
                }
            })
            .collect(),
        next_id: 2,
        selected: 0,
        orientation: 0,
        multi_row: false,
        style: 0,
        fixed_width: 0.,
        fixed_height: 0.,
    }
}

#[cfg(test)]
#[test]
fn vba_multipage_transitions_use_the_new_page_and_never_delay_selection() {
    let mut tabs = default_tabs("Page", Some(4));
    let mut visibility = super::FormVisibility::default();
    visibility.active = true;
    let directions = [
        (0, 1),
        (-1, 1),
        (-1, 0),
        (-1, -1),
        (0, -1),
        (1, -1),
        (1, 0),
        (1, 1),
        (0, 1),
        (-1, 0),
        (0, -1),
        (1, 0),
    ];
    for (index, direction) in directions.into_iter().enumerate() {
        let effect = index as u8 + 1;
        tabs.items[1].transition_effect = effect;
        tabs.items[1].transition_period = 250;
        assert!(visibility.select_tab(3, &mut tabs, 1));
        assert_eq!(tabs.selected, 1);
        let transition = visibility.page_transitions[&3];
        assert_eq!(transition.direction, direction);
        assert_eq!((transition.outgoing, transition.incoming), (4, 5));
        assert_eq!(transition.push, effect >= 9);
        assert_eq!(transition.duration.as_millis(), 250);
        assert!(!visibility.select_tab(3, &mut tabs, 1));
        assert!(visibility.select_tab(3, &mut tabs, 0));
        assert!(visibility.page_transitions.is_empty());
    }
    visibility.hide_requested = true;
    assert!(visibility.select_tab(3, &mut tabs, 1));
    assert!(visibility.page_transitions.is_empty());
}

fn control_event(
    form: &RuntimeForm,
    parent: Option<usize>,
    child: &Value,
    event: &str,
) -> Result<(String, Vec<Value>), HostError> {
    let Some(index) = parent else {
        return Ok((format!("UserForm_{event}"), vec![child.clone()]));
    };
    let control = &form.controls[index];
    if control.kind == ControlKind::Frame {
        let arguments = if event == "AddControl" {
            Vec::new()
        } else {
            vec![child.clone()]
        };
        return Ok((format!("{}_{event}", control.name), arguments));
    }
    let owner = control.parent.and_then(|parent| form.controls.get(parent));
    let (multi_page, position) = owner
        .and_then(|owner| {
            let position = owner
                .tabs
                .as_ref()?
                .items
                .iter()
                .position(|tab| tab.page == Some(index))?;
            Some((owner, position))
        })
        .ok_or_else(|| HostError::new(9, "The containing UserForm Page is unavailable"))?;
    Ok((
        format!("{}_{event}", multi_page.name),
        vec![Value::Long(position as i32), child.clone()],
    ))
}

pub(crate) fn validate_control_name(name: &str) -> Result<(), String> {
    let mut characters = name.chars();
    if !characters.next().is_some_and(char::is_alphabetic)
        || !characters.all(|character| character.is_alphanumeric() || character == '_')
        || name.chars().count() > 40
    {
        return Err("A UserForm control name must start with a letter and contain at most 40 letters, digits, or underscores".into());
    }
    // MS-VBAL 3.3.5.2: reserved identifiers cannot become control members.
    const RESERVED: &str = concat!(
        "Abs AddressOf And Any Array As Attribute Boolean ByRef Byte ByVal Call Case CBool CByte ",
        "CCur CDate CDec CDbl CDecl CInt Circle CLng CLngLng CLngPtr Close Const CSng CStr Currency ",
        "CVar CVErr Date Debug Decimal Declare DefBool DefByte DefCur DefDate DefDbl DefDec DefInt ",
        "DefLng DefLngLng DefLngPtr DefObj DefSng DefStr DefVar Dim Do DoEvents Double Each Else ",
        "ElseIf Empty End EndIf Enum Eqv Erase Event Exit False Fix For Friend Function Get Global ",
        "GoSub GoTo If Imp Implements In Input InputB Int Integer Is LBound Len LenB Let Like ",
        "LineInput Lock Long LongLong LongPtr Loop LSet Me Mod New Next Not Nothing Null On Open ",
        "Option Optional Or ParamArray Preserve Print Private PSet Public Put RaiseEvent ReDim Rem ",
        "Resume Return RSet Scale Seek Select Set Sgn Shared Single Spc Static Stop String Sub Tab ",
        "Then To True Type TypeOf UBound Unlock Until Variant VB_Base VB_Control VB_Creatable ",
        "VB_Customizable VB_Description VB_Exposed VB_Ext_KEY VB_GlobalNameSpace VB_HelpID ",
        "VB_Invoke_Func VB_Invoke_Property VB_Invoke_PropertyPut VB_Invoke_PropertyPutRef ",
        "VB_MemberFlags VB_Name VB_PredeclaredId VB_ProcData VB_TemplateDerived VB_UserMemId ",
        "VB_VarDescription VB_VarHelpID VB_VarMemberFlags VB_VarProcData VB_VarUserMemId ",
        "Wend While With WithEvents Write Xor",
    );
    if RESERVED
        .split_ascii_whitespace()
        .any(|word| name.eq_ignore_ascii_case(word))
    {
        return Err("A reserved VBA identifier cannot be used as a UserForm control name".into());
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::FormControlState;
    use crate::vba_host::{RuntimeForm, WorkbookMacro};
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank};

    #[test]
    fn adds_tabstrip_and_multipage_with_live_default_children() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let mut form = RuntimeForm {
            font: None,
            tag: String::new(),
            name: "RuntimeForm".into(),
            caption: String::new(),
            width: 240.,
            height: 200.,
            close_requested: false,
            visibility: Default::default(),
            abrupt_end: false,
            return_integer: None,
            focus: Default::default(),
            controls: Vec::new(),
        };
        let mut macro_ = WorkbookMacro::load(
            r#"
Option Explicit
Sub Main()
    Dim tabsCtl As MSForms.TabStrip, multiCtl As MSForms.MultiPage
    Dim keptTab As MSForms.Tab, addedTab As MSForms.Tab
    Dim keptPage As MSForms.Page, addedPage As MSForms.Page
    Dim label As MSForms.Label
    Set tabsCtl = Me.Controls.Add("Forms.TabStrip.1", "RuntimeTabs")
    Set multiCtl = Me.Controls.Add("MSForms.MultiPage.1", "RuntimePages")
    Debug.Print tabsCtl.Tabs.Count, tabsCtl.Tabs.Item(0).Name, tabsCtl.Tabs.Item(1).Name
    Debug.Print multiCtl.Pages.Count, multiCtl.Pages.Item(0).Name, multiCtl.Pages.Item(1).Name
    Set keptTab = tabsCtl.Tabs.Item(1)
    Set addedTab = tabsCtl.Tabs.Add(Name:="NewTab", Index:=0)
    Debug.Print tabsCtl.Tabs.Item(2) Is keptTab, tabsCtl.SelectedItem.Name, tabsCtl.Tabs.Item(0) Is addedTab
    Set keptPage = multiCtl.Pages.Item(1)
    Set addedPage = multiCtl.Pages.Add(Name:="Summary", Index:=0)
    Debug.Print multiCtl.Pages.Item(2) Is keptPage, multiCtl.SelectedItem.Name, addedPage.Parent Is multiCtl
    Set label = keptPage.Controls.Add("Forms.Label.1", "Status")
    Debug.Print label.Parent Is keptPage, keptPage.Controls.Count, Me.Controls.Count
    multiCtl.Value = 2
    Debug.Print multiCtl.SelectedItem Is keptPage
End Sub
Private Sub RuntimePages_AddControl(ByVal position As Long, ByVal item As MSForms.Control)
    Debug.Print "added", position, item.Name
End Sub
"#,
        )
        .unwrap();
        let execution = macro_
            .invoke_form(&mut document, worksheet, "Main", &mut form, &mut true)
            .unwrap();
        assert_eq!(
            execution.immediate_output,
            [
                "2\tTab1\tTab2",
                "2\tPage1\tPage2",
                "True\tTab1\tTrue",
                "True\tPage1\tTrue",
                "added\t2\tStatus",
                "True\t1\t2",
                "True",
            ]
        );
        assert_eq!(form.controls.len(), 6);
        assert_eq!(form.controls[5].parent, Some(3));
    }

    #[test]
    fn removes_added_controls_without_reusing_handles_and_dispatches_removed_argument() {
        let mut document = Document::new(blank(Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let mut form = RuntimeForm {
            font: None,
            tag: String::new(),
            name: "RuntimeForm".into(),
            caption: String::new(),
            width: 240.,
            height: 200.,
            close_requested: false,
            visibility: Default::default(),
            abrupt_end: false,
            return_integer: None,
            focus: Default::default(),
            controls: Vec::new(),
        };
        let mut macro_ = WorkbookMacro::load(
            r#"
Option Explicit
Private first As MSForms.Control
Sub Main()
    Dim second As MSForms.Control, replacement As MSForms.Control
    Dim frame As MSForms.Frame, multi As MSForms.MultiPage, current As MSForms.Page
    Dim retainedChild As MSForms.Control
    Set first = Me.Controls.Add("Forms.TextBox.1", "Status")
    Set second = Me.Controls.Add("Forms.TextBox.1", "Other")
    Me.Controls.Add "Forms.Label.1", "Cascade"
    Me.Controls.Remove CollectionIndex:=0
    Debug.Print Me.Controls(0) Is second, second.TabIndex, Me.Controls.Count
    Set replacement = Me.Controls.Add("Forms.Label.1", "Status")
    Debug.Print replacement Is first
    Set frame = Me.Controls.Add("Forms.Frame.1", "RuntimeFrame")
    frame.Controls.Add "Forms.Label.1", "FrameLabel"
    frame.Controls.Remove "FrameLabel"
    Debug.Print frame.Controls.Count
    Set retainedChild = frame.Controls.Add("Forms.Label.1", "FrameLabel")
    Set multi = Me.Controls.Add("Forms.MultiPage.1", "RuntimeMulti")
    Set current = multi.Pages(1)
    current.Controls.Add "Forms.Label.1", "PageLabel"
    current.Controls.Remove "PageLabel"
    Debug.Print current.Controls.Count
    On Error Resume Next
    Debug.Print first.Name
    Debug.Print Err.Number <> 0
    Err.Clear
    Me.Controls.Remove "RuntimeFrame"
    Debug.Print Err.Number, Me.Controls.Count
    Debug.Print retainedChild.Name
    Debug.Print Err.Number <> 0
    Err.Clear
    current.Controls.Add "Forms.Label.1", "PageLabel"
    Me.Controls.Remove "RuntimeMulti"
    Debug.Print Err.Number, Me.Controls.Count
    Debug.Print current.Name
    Debug.Print Err.Number <> 0
    On Error GoTo 0
    Me.Controls.Clear
    Debug.Print Me.Controls.Count
    Me.Controls.Clear
    Debug.Print Me.Controls.Count
End Sub
Private Sub UserForm_RemoveControl(ByVal item As MSForms.Control)
    Debug.Print "form", item.Name, item Is first, item.Parent Is Me, Me.Controls.Count
    If item Is first Then
        Me.Controls.Remove "Cascade"
        Debug.Print "after nested removal", item.Name
    End If
End Sub
Private Sub RuntimeFrame_RemoveControl(ByVal item As MSForms.Control)
    Debug.Print "frame", item.Name, item.Parent Is RuntimeFrame, RuntimeFrame.Controls.Count
End Sub
Private Sub RuntimeMulti_RemoveControl(ByVal position As Long, ByVal item As MSForms.Control)
    Debug.Print "page", position, item.Name, RuntimeMulti.Pages(position).Controls.Count
End Sub
"#,
        )
        .unwrap();
        let execution = macro_
            .invoke_form(&mut document, worksheet, "Main", &mut form, &mut true)
            .unwrap();
        assert_eq!(
            execution.immediate_output,
            [
                "form\tStatus\tTrue\tTrue\t2",
                "form\tCascade\tFalse\tTrue\t1",
                "after nested removal\tStatus",
                "True\t0\t1",
                "False",
                "frame\tFrameLabel\tTrue\t0",
                "0",
                "page\t1\tPageLabel\t0",
                "0",
                "True",
                "form\tRuntimeFrame\tFalse\tTrue\t3",
                "0\t3",
                "True",
                "form\tRuntimeMulti\tFalse\tTrue\t2",
                "0\t2",
                "True",
                "form\tOther\tFalse\tTrue\t0",
                "form\tStatus\tFalse\tTrue\t0",
                "0",
                "0",
            ]
        );
        assert!(matches!(form.controls[0].state, FormControlState::Detached));
        assert!(!form.control_enabled(0));
        assert!((0..form.controls.len()).all(|index| !form.control_enabled(index)));
    }
}
