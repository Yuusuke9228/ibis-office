// SPDX-License-Identifier: AGPL-3.0-only

//! `Application.OnKey Key, [Procedure]`.
//!
//! The assignments live with the workbook's event runtime, like OnTime: the
//! editor asks [`super::WorkbookMacro::key_assignment`] for each key pressed
//! on the grid and runs the procedure (or swallows the key when it was
//! disabled with `""`). `OnKey Key` alone gives the key back to ibisOffice.

use std::collections::BTreeMap;

use super::{HostError, Value, WorksheetHost};

pub(super) const PARAMETERS: &[&str] = &["key", "procedure"];
const MAX_ASSIGNMENTS: usize = 256;

/// A key in OnKey's notation, normalized: modifiers and the key's name as
/// gpui names it (`"f5"`, `"enter"`, `"k"`).
#[derive(Clone, Debug, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) struct KeySpec {
    pub(crate) control: bool,
    pub(crate) shift: bool,
    pub(crate) alt: bool,
    pub(crate) command: bool,
    pub(crate) key: String,
}

/// What a key does now that a macro assigned it.
#[derive(Clone, Debug, PartialEq, Eq)]
pub(crate) enum KeyAssignment {
    /// Nothing happens (`OnKey "{F1}", ""`).
    Disabled,
    /// Run this procedure (as `Application.Run` names it).
    Run(String),
}

pub(super) type KeyAssignments = BTreeMap<KeySpec, KeyAssignment>;

fn named_key(name: &str) -> Option<&'static str> {
    Some(match name {
        "enter" | "return" => "enter",
        "tab" => "tab",
        "esc" | "escape" => "escape",
        "backspace" | "bs" | "bksp" => "backspace",
        "delete" | "del" => "delete",
        "insert" | "ins" => "insert",
        "home" => "home",
        "end" => "end",
        "pgup" => "pageup",
        "pgdn" => "pagedown",
        "up" => "up",
        "down" => "down",
        "left" => "left",
        "right" => "right",
        "clear" => "clear",
        "help" => "help",
        "break" => "pause",
        "capslock" => "capslock",
        "numlock" => "numlock",
        "scrolllock" => "scrolllock",
        "f1" => "f1",
        "f2" => "f2",
        "f3" => "f3",
        "f4" => "f4",
        "f5" => "f5",
        "f6" => "f6",
        "f7" => "f7",
        "f8" => "f8",
        "f9" => "f9",
        "f10" => "f10",
        "f11" => "f11",
        "f12" => "f12",
        "f13" => "f13",
        "f14" => "f14",
        "f15" => "f15",
        "+" => "+",
        "^" => "^",
        "%" => "%",
        "~" => "~",
        "(" => "(",
        ")" => ")",
        "{" => "{",
        "}" => "}",
        "[" => "[",
        "]" => "]",
        _ => return None,
    })
}

/// Parse `"^+{F5}"`, `"%k"`, `"~"`.
pub(crate) fn parse(text: &str) -> Option<KeySpec> {
    let mut spec = KeySpec {
        control: false,
        shift: false,
        alt: false,
        command: false,
        key: String::new(),
    };
    let mut rest = text;
    loop {
        let mut chars = rest.chars();
        match chars.next()? {
            '^' if rest.len() > 1 => spec.control = true,
            '+' if rest.len() > 1 => spec.shift = true,
            '%' if rest.len() > 1 => spec.alt = true,
            '*' if rest.len() > 1 => spec.command = true,
            _ => break,
        }
        rest = chars.as_str();
    }
    spec.key = if let Some(inner) = rest
        .strip_prefix('{')
        .and_then(|inner| inner.strip_suffix('}'))
    {
        named_key(&inner.to_ascii_lowercase())?.to_owned()
    } else if rest == "~" {
        "enter".to_owned()
    } else {
        let mut chars = rest.chars();
        let key = chars.next()?;
        if chars.next().is_some() || key.is_control() {
            return None;
        }
        key.to_lowercase().collect()
    };
    Some(spec)
}

impl WorksheetHost<'_> {
    pub(super) fn application_on_key(
        &mut self,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if !self.ranges.scheduler_active || self.debugger.is_some() {
            return Err(HostError::new(
                1004,
                "OnKey is unavailable for this workbook session",
            ));
        }
        let present = |index: usize| {
            arguments
                .get(index)
                .filter(|value| !matches!(value, Value::Missing))
        };
        if arguments.len() > 2 {
            return Err(HostError::new(450, "OnKey takes Key and Procedure"));
        }
        let key = match present(0) {
            Some(Value::Text(text)) => text.clone(),
            Some(_) => return Err(HostError::new(13, "OnKey Key must be a string")),
            None => return Err(HostError::new(449, "OnKey requires Key")),
        };
        let spec = parse(&key).ok_or_else(|| {
            HostError::new(
                1004,
                format!("Method 'OnKey' of object '_Application' failed: {key}"),
            )
        })?;
        let assignment = match present(1) {
            None => {
                self.ranges.key_assignments.remove(&spec);
                return Ok(Some(Value::Empty));
            }
            Some(Value::Text(procedure)) if procedure.is_empty() => KeyAssignment::Disabled,
            Some(Value::Text(procedure)) => {
                KeyAssignment::Run(self.local_macro_name(procedure)?.to_owned())
            }
            Some(_) => return Err(HostError::new(13, "OnKey Procedure must be a string")),
        };
        if self.ranges.key_assignments.len() >= MAX_ASSIGNMENTS
            && !self.ranges.key_assignments.contains_key(&spec)
        {
            return Err(HostError::new(28, "VBA key assignment limit exceeded"));
        }
        self.ranges.key_assignments.insert(spec, assignment);
        Ok(Some(Value::Empty))
    }
}

#[cfg(test)]
mod tests {
    use super::{KeySpec, parse};

    #[test]
    fn parses_on_key_notation() {
        let spec = |control, shift, alt, key: &str| KeySpec {
            control,
            shift,
            alt,
            command: false,
            key: key.into(),
        };
        assert_eq!(parse("^+K"), Some(spec(true, true, false, "k")));
        assert_eq!(parse("%{F5}"), Some(spec(false, false, true, "f5")));
        assert_eq!(parse("~"), Some(spec(false, false, false, "enter")));
        assert_eq!(parse("{PGDN}"), Some(spec(false, false, false, "pagedown")));
        assert_eq!(parse("^{+}"), Some(spec(true, false, false, "+")));
        assert_eq!(parse("+"), Some(spec(false, false, false, "+")));
        assert_eq!(parse("{NOPE}"), None);
        assert_eq!(parse("ab"), None);
        assert_eq!(parse(""), None);
    }
}
