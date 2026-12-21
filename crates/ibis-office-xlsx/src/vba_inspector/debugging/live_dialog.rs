// SPDX-License-Identifier: AGPL-3.0-only

use super::DebugAction;

// IDOK and IDCANCEL preserve the standard Enter/Escape behavior.
const ACTIONS: [u16; 5] = [1, 3, 4, 5, 2];
const BODY: u16 = 100;

fn action(id: isize) -> DebugAction {
    match id {
        1 => DebugAction::Continue,
        3 => DebugAction::StepInto,
        4 => DebugAction::StepOver,
        5 => DebugAction::StepOut,
        _ => DebugAction::Stop,
    }
}

// DLGTEMPLATE is a stream of WORDs. Each DLGITEMTEMPLATE must start on
// a DWORD boundary, including after localized UTF-16 control captions.
fn template(labels: &[String; 5]) -> Vec<u32> {
    fn string(words: &mut Vec<u16>, value: &str) {
        // An initial 0xffff encodes a resource ordinal, not a string.
        words.extend(value.encode_utf16().map(|u| match u {
            0 | 0xffff => 0xfffd,
            _ => u,
        }));
        words.push(0);
    }
    // WS_POPUP | WS_CAPTION | WS_SYSMENU | DS_CENTER | DS_SETFONT | DS_MODALFRAME
    let mut words = vec![0x0840 | 0x80, 0x80c8, 0, 0, 6, 0, 0, 410, 205, 0, 0];
    string(&mut words, "ibisOffice VBA");
    words.push(9);
    string(&mut words, "Segoe UI");
    for (i, label) in labels.iter().enumerate() {
        if words.len() % 2 != 0 {
            words.push(0);
        }
        // Child, visible, tab stop. The first button is the default.
        words.extend([
            u16::from(i == 0),
            0x5001,
            0,
            0,
            8 + i as u16 * 80,
            179,
            74,
            18,
            ACTIONS[i],
            0xffff,
            0x0080,
        ]);
        string(&mut words, &label.replace('&', "&&"));
        words.push(0);
    }
    if words.len() % 2 != 0 {
        words.push(0);
    }
    // Scrollable read-only multiline edit. The debug text is set separately
    // during WM_INITDIALOG and never interpreted as template data.
    words.extend([
        0x0844, 0x50a1, 0, 0, 8, 8, 394, 164, BODY, 0xffff, 0x0081, 0, 0, 0,
    ]);
    words
        .chunks_exact(2)
        .map(|pair| u32::from(pair[0]) | (u32::from(pair[1]) << 16))
        .collect()
}

#[cfg(windows)]
pub(super) fn show(message: &str, captions: [String; 5]) -> Option<DebugAction> {
    run_dialog(
        message,
        captions,
        #[cfg(test)]
        None,
    )
}

#[cfg(all(windows, test))]
const TEST_TAB_ENTER: u16 = u16::MAX;

#[cfg(all(windows, test))]
std::thread_local! {
    static TEST_BUTTON: std::cell::Cell<Option<u16>> = const { std::cell::Cell::new(None) };
}

#[cfg(windows)]
pub(super) fn run_dialog(
    message: &str,
    captions: [String; 5],
    #[cfg(test)] button: Option<u16>,
) -> Option<DebugAction> {
    use windows::{
        Win32::{
            Foundation::{HWND, LPARAM, WPARAM},
            UI::WindowsAndMessaging::{
                DialogBoxIndirectParamW, EndDialog, SetDlgItemTextW, WM_CLOSE, WM_COMMAND,
                WM_INITDIALOG,
            },
        },
        core::{HSTRING, PCWSTR},
    };

    unsafe extern "system" fn dialog(window: HWND, msg: u32, w: WPARAM, l: LPARAM) -> isize {
        match msg {
            WM_INITDIALOG => {
                // The caller keeps its HSTRING alive until the modal call returns.
                if unsafe { SetDlgItemTextW(window, i32::from(BODY), PCWSTR(l.0 as *const u16)) }
                    .is_err()
                {
                    let _ = unsafe { EndDialog(window, -1) };
                }
                #[cfg(test)]
                if let Some(id) = TEST_BUTTON.get() {
                    use windows::Win32::UI::WindowsAndMessaging::{GetDlgItem, PostMessageW};
                    // Drive only this test dialog, using the actual button's
                    // click notification rather than synthesizing WM_COMMAND.
                    let posted = unsafe {
                        if id == TEST_TAB_ENTER {
                            use windows::Win32::UI::WindowsAndMessaging::WM_KEYDOWN;
                            // IsDialogMessage processes Tab and Enter in the real
                            // modal loop. A trailing close bounds a failed test.
                            GetDlgItem(Some(window), 1).and_then(|first| {
                                PostMessageW(Some(first), WM_KEYDOWN, WPARAM(9), LPARAM(1))?;
                                PostMessageW(Some(window), WM_KEYDOWN, WPARAM(13), LPARAM(1))?;
                                PostMessageW(Some(window), WM_CLOSE, WPARAM(0), LPARAM(0))
                            })
                        } else if id == 0 {
                            PostMessageW(Some(window), WM_CLOSE, WPARAM(0), LPARAM(0))
                        } else {
                            GetDlgItem(Some(window), i32::from(id)).and_then(|control| {
                                PostMessageW(Some(control), 0x00f5, WPARAM(0), LPARAM(0))
                            })
                        }
                    };
                    if posted.is_err() {
                        let _ = unsafe { EndDialog(window, -1) };
                    }
                }
                return 1;
            }
            WM_CLOSE => {
                let _ = unsafe { EndDialog(window, 2) };
            }
            WM_COMMAND if w.0 <= u16::MAX as usize && ACTIONS.contains(&(w.0 as u16)) => {
                let _ = unsafe { EndDialog(window, w.0 as isize) };
            }
            _ => return 0,
        }
        1
    }

    let message = message.replace("\r\n", "\n").replace('\n', "\r\n");
    // A nested message loop on the editor thread would re-enter its borrowed model.
    std::thread::Builder::new()
        .spawn(move || {
            #[cfg(test)]
            TEST_BUTTON.set(button);
            let body = HSTRING::from(message.replace('\0', "\u{fffd}"));
            let data = template(&captions);
            // The DWORD vector owns the aligned template for the entire call.
            let id = unsafe {
                DialogBoxIndirectParamW(
                    None,
                    data.as_ptr().cast(),
                    None,
                    Some(dialog),
                    LPARAM(body.as_ptr() as isize),
                )
            };
            (id > 0).then(|| action(id))
        })
        .ok()?
        .join()
        .ok()?
}

#[cfg(test)]
mod tests {
    use super::*;

    #[cfg(windows)]
    #[test]
    fn vba_live_windows_native_buttons_and_title_close() {
        for (id, expected) in [
            (1, DebugAction::Continue),
            (3, DebugAction::StepInto),
            (4, DebugAction::StepOver),
            (5, DebugAction::StepOut),
            (2, DebugAction::Stop),
            (0, DebugAction::Stop),
            (TEST_TAB_ENTER, DebugAction::StepInto),
        ] {
            let labels = ["続行", "Into", "Over", "Out", "中止"].map(String::from);
            assert_eq!(
                run_dialog("Sheet1\ncount = 4", labels, Some(id)),
                Some(expected)
            );
        }
    }

    #[test]
    fn vba_live_windows_dialog_keeps_unicode_controls_aligned_and_cancellation_safe() {
        let labels = ["実行", "Into", "🧪", "A&B", "Stop\0\u{ffff}"].map(String::from);
        let data = template(&labels);
        let words: Vec<_> = data
            .iter()
            .flat_map(|&d| [d as u16, (d >> 16) as u16])
            .collect();
        assert_eq!(words[4], 6);
        let mut at = 11;
        let skip = |start: usize| start + words[start..].iter().position(|&v| v == 0).unwrap() + 1;
        at = skip(at) + 1;
        at = skip(at);
        for id in ACTIONS.into_iter().chain([BODY]) {
            at = at.next_multiple_of(2);
            assert_eq!(words[at + 8], id);
            assert_eq!(words[at + 9], 0xffff);
            assert_eq!(words[at + 10], if id == BODY { 0x81 } else { 0x80 });
            at = skip(at + 11);
            assert_eq!(words[at], 0);
            at += 1;
        }
        assert_eq!(at.next_multiple_of(2), words.len());
        assert_eq!(
            ACTIONS.map(|id| action(id as isize)),
            [
                DebugAction::Continue,
                DebugAction::StepInto,
                DebugAction::StepOver,
                DebugAction::StepOut,
                DebugAction::Stop,
            ]
        );
        assert_eq!(action(-1), DebugAction::Stop);
    }
}
