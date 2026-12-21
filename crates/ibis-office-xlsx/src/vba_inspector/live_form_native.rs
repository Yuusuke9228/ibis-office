// SPDX-License-Identifier: AGPL-3.0-only

//! Isolated Windows desktop probe. Run alone on an interactive desktop.
use crate::ext::*;
use crate::shell::{
    app_hooks,
    editor::BaseEditor,
    format::{Driver, FormatDriver},
};
use gpui_kit::{AppContext, WindowOptions};
use ibis_formats::Kind;
use std::time::Duration;

#[test]
fn vba_two_native_modeless_windows_transfer_keyboard_focus() {
    static WORKBOOK: Driver<crate::Workbook> = Driver::new();
    static DRIVERS: [(Kind, &dyn FormatDriver); 1] = [(Kind::Workbook, &WORKBOOK)];
    app_hooks::register(app_hooks::AppHooks {
        app_init: gpui_kit::component::init,
        drivers: &DRIVERS,
    });
    let code = r#"
Private first As Object, second As Object
Sub Main()
    Set first = New UserForm1
    first.Caption = "ibis focus probe A"
    first.Controls.Add "Forms.TextBox.1", "EntryA"
    first.Cycle = 0
    first.Show vbModeless
    Set second = New UserForm1
    second.Caption = "ibis focus probe B"
    second.Controls.Add "Forms.TextBox.1", "EntryB"
    second.Cycle = 0
    second.Show vbModeless
End Sub
"#;
    let project = super::super::writer::create_workbook_project(code, "ThisWorkbook", &[])
        .and_then(super::super::writer::append_blank_form)
        .unwrap();
    let modules = super::super::inspect_project(project).unwrap();
    let entry = modules
        .iter()
        .position(|m| m.kind == super::super::ModuleKind::Standard)
        .unwrap();
    let mut runner = super::super::compile_workbook_module(&modules, entry, &[]).unwrap();
    let passed = std::rc::Rc::new(std::cell::Cell::new(false));
    let result = passed.clone();
    gpui_kit::application().run(move |cx| {
        gpui_kit::component::init(cx);
        let home = cx
            .open_window(WindowOptions::default(), |window, cx| {
                let editor =
                    cx.new(|cx| BaseEditor::new(ibis_formats::blank(Kind::Workbook), window, cx));
                cx.new(|cx| gpui_kit::component::Root::new(editor, window, cx))
            })
            .unwrap();
        let editor = home
            .update(cx, |root, window, cx| {
                let editor = root.view().clone().downcast::<BaseEditor>().unwrap();
                editor.update(cx, |editor, cx| {
                    editor.open_vba_inspector(window, cx);
                    runner.allow_modeless_forms(true);
                    runner
                        .invoke(&mut editor.document, editor.current_slide, "Main", &[])
                        .unwrap();
                    runner.allow_modeless_forms(false);
                    editor
                        .wb_mut()
                        .panels
                        .vba_inspector
                        .as_mut()
                        .unwrap()
                        .loaded = Some((entry, runner, Default::default()));
                    editor.refresh_modeless_vba_forms(window, cx);
                });
                editor
            })
            .unwrap();
        cx.spawn(async move |cx| {
            cx.background_executor()
                .timer(Duration::from_millis(900))
                .await;
            let forms = cx.update(|cx| {
                editor
                    .read(cx)
                    .wb()
                    .panels
                    .vba_inspector
                    .as_ref()
                    .unwrap()
                    .modeless_forms
                    .iter()
                    .map(|(&id, form)| (id, form.native_window.unwrap()))
                    .collect::<Vec<_>>()
            });
            assert_eq!(forms.len(), 2);
            for from in [0, 1] {
                cx.update(|cx| {
                    forms[from]
                        .1
                        .update(cx, |_, window, cx| {
                            crate::shell::front::focus_tool_window(window);
                            let panel = editor.read(cx).wb().panels.vba_inspector.as_ref().unwrap();
                            let focus = panel.modeless_forms[&forms[from].0]
                                .control_focus_at(0, cx)
                                .unwrap();
                            focus.focus(window, cx);
                        })
                        .unwrap();
                });
                cx.background_executor()
                    .timer(Duration::from_millis(350))
                    .await;
                cx.update(|cx| {
                    forms[from]
                        .1
                        .update(cx, |_, window, cx| {
                            assert!(window.is_window_active());
                            let key = if from == 0 { "tab" } else { "shift-tab" };
                            let panel = editor.read(cx).wb().panels.vba_inspector.as_ref().unwrap();
                            let form = &panel.modeless_forms[&forms[from].0];
                            let focused = form.focused_control(window, cx);
                            let route = super::form_tab_route(&form.model, focused, from == 1);
                            assert_eq!(focused, Some(0));
                            assert_eq!(route, (Some(0), true));
                            let handled = window
                                .dispatch_keystroke(gpui_kit::Keystroke::parse(key).unwrap(), cx);
                            assert!(handled, "unhandled {key}");
                        })
                        .unwrap();
                });
                cx.background_executor()
                    .timer(Duration::from_millis(450))
                    .await;
                cx.update(|cx| {
                    let (id, handle) = forms[1 - from];
                    handle
                        .update(cx, |_, window, cx| {
                            assert!(window.is_window_active());
                            let panel = editor.read(cx).wb().panels.vba_inspector.as_ref().unwrap();
                            let focus = panel.modeless_forms[&id].control_focus_at(0, cx).unwrap();
                            assert!(focus.is_focused(window));
                        })
                        .unwrap();
                });
            }
            // Closing the last native window can synchronously end run().
            // Both windows have passed their activation and focus checks.
            result.set(true);
            // Drop subscriptions and focus handles before the test platform
            // checks for retained entities at shutdown.
            cx.update(|cx| {
                for (_, handle) in forms {
                    handle
                        .update(cx, |_, window, _| window.remove_window())
                        .unwrap();
                }
                home.update(cx, |_, window, _| window.remove_window())
                    .unwrap();
            });
            drop(editor);
            cx.update(|cx| cx.quit());
        })
        .detach();
    });
    assert!(passed.get());
}
