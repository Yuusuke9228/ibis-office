// SPDX-License-Identifier: AGPL-3.0-only

//! Application-level environment settings that real-world macros toggle around
//! their work (ScreenUpdating, Cursor, EnableCancelKey, ...) and the read-only
//! identity properties (Version, Name, OperatingSystem, ...).
//!
//! The settings are kept per workbook macro runner. They do not change how the
//! grid is painted; they only need to round-trip and validate like Excel so
//! that macros written for Excel run unchanged.

use super::{HostError, Value};

pub(super) const XL_DEFAULT: i32 = -4143;
const XL_NORTHWEST_ARROW: i32 = 1;
const XL_WAIT: i32 = 2;
const XL_IBEAM: i32 = 3;
const XL_DISABLED: i32 = 0;
const XL_INTERRUPT: i32 = 1;
const XL_ERROR_HANDLER: i32 = 2;
const XL_MAXIMIZED: i32 = -4137;
const XL_MINIMIZED: i32 = -4140;
const XL_NORMAL: i32 = -4143;

const APPLICATION_NAME: &str = "Microsoft Excel";
const APPLICATION_VERSION: &str = "16.0";
const STANDARD_FONT: &str = "Calibri";
const STANDARD_FONT_SIZE: i32 = 11;

pub(super) fn constant(name: &str) -> Option<i32> {
    Some(match name {
        "xldefault" | "xlnormal" => XL_DEFAULT,
        "xlnorthwestarrow" => XL_NORTHWEST_ARROW,
        "xlwait" => XL_WAIT,
        "xlibeam" => XL_IBEAM,
        "xldisabled" => XL_DISABLED,
        "xlinterrupt" => XL_INTERRUPT,
        "xlerrorhandler" => XL_ERROR_HANDLER,
        "xlmaximized" => XL_MAXIMIZED,
        "xlminimized" => XL_MINIMIZED,
        _ => return None,
    })
}

#[derive(Clone, Debug, PartialEq)]
pub(super) struct Environment {
    remaining_wait: std::time::Duration,
    screen_updating: bool,
    cursor: i32,
    enable_cancel_key: i32,
    display_status_bar: bool,
    display_formula_bar: bool,
    display_full_screen: bool,
    display_scroll_bars: bool,
    interactive: bool,
    ask_to_update_links: bool,
    enable_animations: bool,
    print_communication: bool,
    window_state: i32,
    caption: Option<String>,
    user_name: Option<String>,
}

// Synchronous automation can run on the UI thread. Bound total blocking
// time across a macro, including repeated calls from event handlers.
const WAIT_BUDGET: std::time::Duration = std::time::Duration::from_secs(5);

impl Default for Environment {
    fn default() -> Self {
        Self {
            remaining_wait: WAIT_BUDGET,
            screen_updating: true,
            cursor: XL_DEFAULT,
            enable_cancel_key: XL_INTERRUPT,
            display_status_bar: true,
            display_formula_bar: true,
            display_full_screen: false,
            display_scroll_bars: true,
            interactive: true,
            ask_to_update_links: true,
            enable_animations: true,
            print_communication: true,
            window_state: XL_MAXIMIZED,
            caption: None,
            user_name: None,
        }
    }
}

/// The names this module answers, for both reading and (where writable) assignment.
pub(super) fn handles(name: &str) -> bool {
    matches!(
        name,
        "screenupdating"
            | "cursor"
            | "enablecancelkey"
            | "displaystatusbar"
            | "displayformulabar"
            | "displayfullscreen"
            | "displayscrollbars"
            | "interactive"
            | "asktoupdatelinks"
            | "enableanimations"
            | "printcommunication"
            | "windowstate"
            | "caption"
            | "username"
            | "visible"
            | "ready"
            | "name"
            | "value"
            | "version"
            | "build"
            | "operatingsystem"
            | "path"
            | "librarypath"
            | "startuppath"
            | "defaultfilepath"
            | "templatespath"
            | "standardfont"
            | "standardfontsize"
            | "organizationname"
            | "wait"
    )
}

impl Environment {
    /// Excel restores these when control returns to the user after a macro.
    pub(super) fn end_of_macro(&mut self) {
        self.remaining_wait = WAIT_BUDGET;
        self.screen_updating = true;
        self.enable_cancel_key = XL_INTERRUPT;
    }

    pub(super) fn get(
        &mut self,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if name == "wait" {
            return wait(arguments, &mut self.remaining_wait).map(Some);
        }
        if !arguments.is_empty() {
            return Err(HostError::new(
                450,
                "Application property takes no arguments",
            ));
        }
        let text = |text: &str| Ok(Some(Value::Text(text.into())));
        match name {
            "screenupdating" => Ok(Some(Value::Boolean(self.screen_updating))),
            "cursor" => Ok(Some(Value::Long(self.cursor))),
            "enablecancelkey" => Ok(Some(Value::Long(self.enable_cancel_key))),
            "displaystatusbar" => Ok(Some(Value::Boolean(self.display_status_bar))),
            "displayformulabar" => Ok(Some(Value::Boolean(self.display_formula_bar))),
            "displayfullscreen" => Ok(Some(Value::Boolean(self.display_full_screen))),
            "displayscrollbars" => Ok(Some(Value::Boolean(self.display_scroll_bars))),
            "interactive" => Ok(Some(Value::Boolean(self.interactive))),
            "asktoupdatelinks" => Ok(Some(Value::Boolean(self.ask_to_update_links))),
            "enableanimations" => Ok(Some(Value::Boolean(self.enable_animations))),
            "printcommunication" => Ok(Some(Value::Boolean(self.print_communication))),
            "windowstate" => Ok(Some(Value::Long(self.window_state))),
            "visible" | "ready" => Ok(Some(Value::Boolean(true))),
            "caption" => text(self.caption.as_deref().unwrap_or(APPLICATION_NAME)),
            "name" | "value" => text(APPLICATION_NAME),
            "username" => Ok(Some(Value::Text(
                self.user_name.clone().unwrap_or_else(system_user_name),
            ))),
            "organizationname" => text(""),
            "version" => text(APPLICATION_VERSION),
            "build" => Ok(Some(Value::Long(0))),
            "operatingsystem" => Ok(Some(Value::Text(operating_system()))),
            "path" | "librarypath" | "startuppath" | "templatespath" => {
                Ok(Some(Value::Text(application_path(name))))
            }
            "defaultfilepath" => Ok(Some(Value::Text(default_file_path()))),
            "standardfont" => text(STANDARD_FONT),
            "standardfontsize" => Ok(Some(Value::Long(STANDARD_FONT_SIZE))),
            _ => Ok(None),
        }
    }

    pub(super) fn set(
        &mut self,
        name: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<bool, HostError> {
        if !handles(name) {
            return Ok(false);
        }
        if !arguments.is_empty() {
            return Err(HostError::new(
                450,
                "Application property takes no arguments",
            ));
        }
        match name {
            "screenupdating" => self.screen_updating = boolean(&value, "ScreenUpdating")?,
            "displaystatusbar" => self.display_status_bar = boolean(&value, "DisplayStatusBar")?,
            "displayformulabar" => self.display_formula_bar = boolean(&value, "DisplayFormulaBar")?,
            "displayfullscreen" => self.display_full_screen = boolean(&value, "DisplayFullScreen")?,
            "displayscrollbars" => self.display_scroll_bars = boolean(&value, "DisplayScrollBars")?,
            "interactive" => self.interactive = boolean(&value, "Interactive")?,
            "asktoupdatelinks" => self.ask_to_update_links = boolean(&value, "AskToUpdateLinks")?,
            "enableanimations" => self.enable_animations = boolean(&value, "EnableAnimations")?,
            "printcommunication" => {
                self.print_communication = boolean(&value, "PrintCommunication")?
            }
            "cursor" => {
                self.cursor = enumeration(
                    &value,
                    &[XL_DEFAULT, XL_NORTHWEST_ARROW, XL_WAIT, XL_IBEAM],
                    "Cursor",
                )?;
            }
            "enablecancelkey" => {
                self.enable_cancel_key = enumeration(
                    &value,
                    &[XL_DISABLED, XL_INTERRUPT, XL_ERROR_HANDLER],
                    "EnableCancelKey",
                )?;
            }
            "windowstate" => {
                self.window_state = enumeration(
                    &value,
                    &[XL_MAXIMIZED, XL_MINIMIZED, XL_NORMAL],
                    "WindowState",
                )?;
            }
            "caption" => {
                self.caption = match value {
                    Value::Empty => None,
                    value => Some(text(&value, "Caption")?),
                };
            }
            "username" => self.user_name = Some(text(&value, "UserName")?),
            "visible" => {
                if !boolean(&value, "Visible")? {
                    return Err(HostError::new(
                        1004,
                        "A workbook macro cannot hide the host application",
                    ));
                }
            }
            _ => return Err(HostError::new(1004, "Application property is read-only")),
        }
        Ok(true)
    }
}

pub(super) fn boolean(value: &Value, label: &str) -> Result<bool, HostError> {
    match value {
        Value::Boolean(value) => Ok(*value),
        Value::Null => Err(HostError::new(94, "Invalid use of Null")),
        Value::Empty => Ok(false),
        Value::Text(text) => match text.trim().to_ascii_lowercase().as_str() {
            "true" => Ok(true),
            "false" => Ok(false),
            other => other
                .parse::<f64>()
                .map(|number| number != 0.)
                .map_err(|_| {
                    HostError::new(13, format!("Application.{label} requires a Boolean value"))
                }),
        },
        other => other
            .worksheet_number()
            .map(|number| number != 0.)
            .ok_or_else(|| {
                HostError::new(13, format!("Application.{label} requires a Boolean value"))
            }),
    }
}

fn enumeration(value: &Value, allowed: &[i32], label: &str) -> Result<i32, HostError> {
    let number = match value {
        Value::Null => return Err(HostError::new(94, "Invalid use of Null")),
        Value::Text(text) => text.trim().parse::<f64>().ok(),
        other => other.worksheet_number(),
    }
    .ok_or_else(|| HostError::new(13, format!("Application.{label} requires a number")))?;
    let rounded = number.round_ties_even();
    if !(f64::from(i32::MIN)..=f64::from(i32::MAX)).contains(&rounded) {
        return Err(HostError::new(6, "Overflow"));
    }
    let rounded = rounded as i32;
    allowed
        .contains(&rounded)
        .then_some(rounded)
        .ok_or_else(|| HostError::new(1004, format!("Invalid Application.{label} value")))
}

pub(super) fn text(value: &Value, label: &str) -> Result<String, HostError> {
    match value {
        Value::Null => Err(HostError::new(94, "Invalid use of Null")),
        Value::Object(_) => Err(HostError::new(
            13,
            format!("Application.{label} requires text"),
        )),
        Value::Text(text) => Ok(text.clone()),
        Value::Utf16(units) => Ok(String::from_utf16_lossy(units)),
        Value::Boolean(value) => Ok(if *value { "True" } else { "False" }.into()),
        other => other
            .worksheet_number()
            .map(|number| number.to_string())
            .ok_or_else(|| HostError::new(13, format!("Application.{label} requires text"))),
    }
}

// The worksheet clock may have only a UTC date before the grid initializes.
// Wait must use the same local calendar day and time as VBA Now and Timer.
fn wait_clock() -> f64 {
    let (day, seconds) = super::local_vba_clock();
    f64::from(day) + seconds / 86_400.
}

/// Application.Wait(Time): blocks until the given clock time and returns True.
fn wait(arguments: &[Value], remaining: &mut std::time::Duration) -> Result<Value, HostError> {
    let time = match arguments {
        [] | [Value::Missing] => return Err(HostError::new(449, "Application.Wait requires Time")),
        [time] => time,
        _ => return Err(HostError::new(450, "Too many Application.Wait arguments")),
    };
    let target = match time {
        Value::Null => return Err(HostError::new(94, "Invalid use of Null")),
        Value::Date(serial) => *serial,
        Value::Text(text) => ibis_calc::eval::convert::parse_date_time(text, false)
            .ok_or_else(|| HostError::new(13, "Application.Wait requires a date or time"))?,
        other => other
            .worksheet_number()
            .ok_or_else(|| HostError::new(13, "Application.Wait requires a date or time"))?,
    };
    // A time-only value means today at that time, as in Excel.
    let now = wait_clock();
    let target = if (0.0..1.0).contains(&target) {
        now.floor() + target
    } else {
        target
    };
    let seconds = (target - now) * 86_400.0;
    if !seconds.is_finite() {
        return Err(HostError::new(6, "Invalid Application.Wait time"));
    }
    if seconds > 0.0 {
        let delay = std::time::Duration::try_from_secs_f64(seconds)
            .map_err(|_| HostError::new(6, "Invalid Application.Wait time"))?;
        *remaining = remaining.checked_sub(delay).ok_or_else(|| {
            HostError::new(1004, "Application.Wait exceeds the synchronous wait limit")
        })?;
        #[cfg(target_family = "wasm")]
        return Err(HostError::new(
            1004,
            "Synchronous waiting is unavailable in the browser",
        ));
        #[cfg(not(target_family = "wasm"))]
        std::thread::sleep(delay);
    }
    Ok(Value::Boolean(true))
}

fn system_user_name() -> String {
    ["USER", "USERNAME", "LOGNAME"]
        .iter()
        .find_map(|key| std::env::var(key).ok().filter(|value| !value.is_empty()))
        .unwrap_or_default()
}

fn operating_system() -> String {
    if cfg!(windows) {
        format!("Windows ({}-bit) NT 10.00", usize::BITS)
    } else if cfg!(target_os = "macos") {
        let arch = if cfg!(target_arch = "aarch64") {
            "ARM"
        } else {
            "Intel"
        };
        format!("Macintosh ({arch})")
    } else {
        format!("{} ({})", std::env::consts::OS, std::env::consts::ARCH)
    }
}

fn application_path(name: &str) -> String {
    let base = std::env::current_exe()
        .ok()
        .and_then(|path| path.parent().map(std::path::Path::to_path_buf))
        .unwrap_or_default();
    let path = match name {
        "librarypath" => base.join("Library"),
        "startuppath" => base.join("XLSTART"),
        "templatespath" => base.join("Templates"),
        _ => base,
    };
    path.to_string_lossy().into_owned()
}

fn default_file_path() -> String {
    ["HOME", "USERPROFILE"]
        .iter()
        .find_map(|key| std::env::var(key).ok().filter(|value| !value.is_empty()))
        .map(|home| {
            std::path::Path::new(&home)
                .join("Documents")
                .to_string_lossy()
                .into_owned()
        })
        .unwrap_or_default()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn settings_validate_and_reset_like_excel() {
        let mut environment = Environment::default();
        assert!(
            environment
                .set("screenupdating", &[], Value::Boolean(false))
                .unwrap()
        );
        assert!(
            environment
                .set("cursor", &[], Value::Long(XL_WAIT))
                .unwrap()
        );
        assert!(
            environment
                .set("enablecancelkey", &[], Value::Integer(0))
                .unwrap()
        );
        assert_eq!(
            environment
                .set("cursor", &[], Value::Long(7))
                .unwrap_err()
                .number,
            1004
        );
        assert_eq!(
            environment
                .set("screenupdating", &[], Value::Null)
                .unwrap_err()
                .number,
            94
        );
        assert_eq!(
            environment
                .set("version", &[], Value::Long(1))
                .unwrap_err()
                .number,
            1004
        );
        assert!(!environment.set("statusbar", &[], Value::Long(1)).unwrap());
        assert_eq!(
            environment.get("screenupdating", &[]).unwrap(),
            Some(Value::Boolean(false))
        );
        environment.end_of_macro();
        assert_eq!(
            environment.get("screenupdating", &[]).unwrap(),
            Some(Value::Boolean(true))
        );
        assert_eq!(
            environment.get("enablecancelkey", &[]).unwrap(),
            Some(Value::Long(XL_INTERRUPT))
        );
        assert_eq!(
            environment.get("cursor", &[]).unwrap(),
            Some(Value::Long(XL_WAIT))
        );
        environment
            .set("caption", &[], Value::Text("Run".into()))
            .unwrap();
        assert_eq!(
            environment.get("caption", &[]).unwrap(),
            Some(Value::Text("Run".into()))
        );
        environment.set("caption", &[], Value::Empty).unwrap();
        assert_eq!(
            environment.get("caption", &[]).unwrap(),
            Some(Value::Text(APPLICATION_NAME.into()))
        );
    }

    #[test]
    fn wait_returns_true_for_a_past_time_and_requires_an_argument() {
        let mut available = WAIT_BUDGET;
        assert_eq!(
            wait(&[Value::Text("00:00:00".into())], &mut available).unwrap(),
            Value::Boolean(true)
        );
        assert_eq!(
            wait(&[Value::Text("invalid".into())], &mut available)
                .unwrap_err()
                .number,
            13
        );
        let mut budget = WAIT_BUDGET;
        assert_eq!(
            wait(&[Value::Date(1.0)], &mut budget).unwrap(),
            Value::Boolean(true)
        );
        assert_eq!(wait(&[], &mut budget).unwrap_err().number, 449);
        assert_eq!(wait(&[Value::Null], &mut budget).unwrap_err().number, 94);
    }

    #[test]
    fn vba_wait_rejects_over_budget_requests_without_sleeping_or_claiming_success() {
        let now = super::wait_clock();
        let mut env = Environment::default();
        assert_eq!(
            env.get("wait", &[Value::Date(now + 1.)])
                .unwrap_err()
                .number,
            1004
        );
        assert_eq!(env.remaining_wait, WAIT_BUDGET);
        assert_eq!(
            env.get("wait", &[Value::Date(f64::NAN)])
                .unwrap_err()
                .number,
            6
        );
        assert_eq!(
            env.set("visible", &[], Value::Boolean(false))
                .unwrap_err()
                .number,
            1004
        );
        env.remaining_wait = std::time::Duration::ZERO;
        env.end_of_macro();
        assert_eq!(env.remaining_wait, WAIT_BUDGET);
    }

    #[test]
    fn vba_wait_now_uses_the_runtime_clock_without_a_grid_clock() {
        use ibis_doc_model::Document;
        use ibis_formats::{Kind, blank};
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Debug.Print Application.Wait(Now)
    Debug.Print Application.Wait(Now - 1)
    On Error Resume Next
    Application.Wait Now + 1
    Debug.Print Err.Number
End Sub
"#;
        let run = crate::vba_host::run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["True", "True", "1004"]);
    }

    #[test]
    fn macros_toggle_environment_settings_through_application() {
        use ibis_doc_model::Document;
        use ibis_formats::{Kind, blank};
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result = crate::vba_host::run_workbook_macro(
            &mut document,
            sheet,
            r#"
Sub Main()
    Application.ScreenUpdating = False
    Application.Cursor = xlWait
    Application.EnableCancelKey = xlErrorHandler
    Application.Calculation = xlCalculationManual
    Debug.Print Application.ScreenUpdating, Application.Cursor, Application.EnableCancelKey
    Debug.Print Application.Name, Application.Version, Application.Ready, Application.Visible
    Debug.Print Application.Wait(Time:=Now - 1), TypeName(Application.ThisWorkbook)
    On Error Resume Next
    Application.Cursor = 99
    Debug.Print Err.Number
    Err.Clear
    Application.Version = "1"
    Debug.Print Err.Number
    On Error GoTo 0
    Application.Cursor = xlDefault
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    Debug.Print Application.ScreenUpdating, Application.Cursor
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "False\t2\t2",
                "Microsoft Excel\t16.0\tTrue\tTrue",
                "True\tWorkbook",
                "1004",
                "1004",
                "True\t-4143",
            ]
        );
    }
}
