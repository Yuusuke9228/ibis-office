// SPDX-License-Identifier: AGPL-3.0-only

use ibis_vba::{HostError, HostEvent, ObjectHandle, Value};

use super::{
    CONTROL_HANDLE_MASK, CommandKeys, ControlKind, FormPicture, ListBox, NumericControl,
    RuntimeControl, RuntimeForm, WorksheetHost, address_flag,
};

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
        let (kind, prefix, width, height) = match prog_id.to_ascii_lowercase().as_str() {
            "forms.label.1" | "msforms.label.1" => (ControlKind::Label, "Label", 72., 18.),
            "forms.frame.1" | "msforms.frame.1" => (ControlKind::Frame, "Frame", 144., 90.),
            "forms.textbox.1" | "msforms.textbox.1" => (ControlKind::TextBox, "TextBox", 72., 18.),
            "forms.image.1" | "msforms.image.1" => (ControlKind::Image, "Image", 72., 72.),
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
            _ => {
                return Err(HostError::new(
                    429,
                    format!("Unsupported UserForm control ProgID: {prog_id}"),
                ));
            }
        };
        let visible = address_flag(arguments.get(2), true)?;
        let form = self
            .form
            .as_deref_mut()
            .ok_or_else(|| HostError::new(91, "The UserForm is unavailable"))?;
        let index = form.controls.len();
        if index >= 1024 {
            return Err(HostError::new(28, "Too many UserForm controls"));
        }
        let name_in_use = |name: &str| {
            form.controls.iter().enumerate().any(|(index, control)| {
                control.name.eq_ignore_ascii_case(name) && form.contains_control(index)
            })
        };
        let name = match arguments.get(1) {
            Some(Value::Text(value)) if !value.is_empty() => {
                validate_control_name(value)
                    .map_err(|description| HostError::new(380, description))?;
                if name_in_use(value) {
                    return Err(HostError::new(
                        380,
                        "The UserForm control name is already in use",
                    ));
                }
                value.clone()
            }
            None | Some(Value::Missing | Value::Empty | Value::Text(_)) => (1..=index + 1)
                .map(|number| format!("{prefix}{number}"))
                .find(|name| !name_in_use(name))
                .expect("there are more candidate names than existing controls"),
            _ => return Err(HostError::new(13, "Controls.Add Name must be text")),
        };
        let value = Value::Object(ObjectHandle(CONTROL_HANDLE_MASK | index as u64));
        let (procedure, event_arguments) = add_control_event(form, parent, &value)?;
        let list = match kind {
            ControlKind::ListBox => Some(ListBox::default()),
            ControlKind::ComboBox { editable: true } => Some(ListBox::editable(String::new())),
            _ => None,
        };
        let tab_stop = matches!(
            kind,
            ControlKind::Button(_) | ControlKind::TextBox | ControlKind::Numeric(_)
        ) || kind.toggles()
            || list.is_some();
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
            tabs: None,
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
        self.pending_events.push(HostEvent {
            procedure,
            arguments: event_arguments,
            route: None,
            context: None,
        });
        Ok(value)
    }
}

fn add_control_event(
    form: &RuntimeForm,
    parent: Option<usize>,
    added: &Value,
) -> Result<(String, Vec<Value>), HostError> {
    let Some(index) = parent else {
        return Ok(("UserForm_AddControl".into(), vec![added.clone()]));
    };
    let control = &form.controls[index];
    if control.kind == ControlKind::Frame {
        return Ok((format!("{}_AddControl", control.name), Vec::new()));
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
        format!("{}_AddControl", multi_page.name),
        vec![Value::Long(position as i32), added.clone()],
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
