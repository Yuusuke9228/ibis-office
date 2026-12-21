// SPDX-License-Identifier: AGPL-3.0-only

use ibis_formats::Kind;

use super::{EXPLORER_SIDE, PROJECT_PLACEMENT, save_new_project_copy};
use crate::ext::*;
use crate::scenarios::SheetSteps as _;
use crate::shell::dialog::DialogMode;
use crate::shell::scenario::{Scenario, button_probe};

pub(crate) fn dock_and_reopen_keeps_the_inspector_draft() {
    let directory = tempfile::tempdir().unwrap();
    let path = directory.path().join("InspectorDock.xlsm");
    let workbook = ibis_formats::open(ibis_formats::blank_file(Kind::Workbook).unwrap()).unwrap();
    let original = "Sub Main()\n    Debug.Print 1\nEnd Sub";
    let draft = "Sub Main()\n    Debug.Print 37\nEnd Sub";
    save_new_project_copy(&workbook.source, &workbook.presentation, original, &path).unwrap();
    let mut scenario = Scenario::open_sized(path.to_str().unwrap(), 1380.);
    crate::shell::settings::set(PROJECT_PLACEMENT, "floating");
    crate::shell::settings::set(EXPLORER_SIDE, "left");
    scenario.key("alt-f11");
    scenario.settle();
    let code_id = scenario.update(|editor, window, cx| {
        assert_eq!(editor.dialog.mode, DialogMode::Modeless);
        let panel = editor.wb_mut().panels.vba_inspector.as_mut().unwrap();
        let module = panel
            .modules
            .iter()
            .position(|module| module.name == "Module1")
            .unwrap();
        panel.select_module(module, window, cx);
        panel
            .code
            .update(cx, |code, cx| code.set_value(draft, window, cx));
        panel.code.entity_id()
    });
    let _probe = button_probe::Probe::new();
    scenario.update(|_, _, cx| cx.notify());
    button_probe::click(&mut scenario, "vba-project-explorer-side");
    scenario.settle();
    scenario.with(|editor, _| {
        let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
        assert!(panel.explorer_right);
        assert_eq!(
            crate::shell::settings::get(EXPLORER_SIDE).as_deref(),
            Some("right")
        );
    });
    button_probe::click(&mut scenario, "vba-inspector-placement");
    scenario.settle();
    scenario.with(|editor, cx| {
        let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
        assert!(panel.docked);
        assert_eq!(
            crate::shell::settings::get(PROJECT_PLACEMENT).as_deref(),
            Some("docked")
        );
        assert_eq!(panel.code.entity_id(), code_id);
        assert_eq!(panel.code.read(cx).value().as_str(), draft);
    });
    scenario.update(|editor, _, cx| {
        editor.begin_sheet_settings();
        assert!(!editor.wb().panels.vba_inspector.as_ref().unwrap().open);
        cx.notify();
    });
    scenario.key("alt-f11");
    scenario.settle();
    button_probe::click(&mut scenario, "vba-inspector-placement");
    scenario.settle();
    scenario.with(|editor, cx| {
        let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
        assert_eq!(editor.dialog.mode, DialogMode::Modeless);
        assert!(panel.open);
        assert!(panel.explorer_right);
        assert_eq!(
            crate::shell::settings::get(PROJECT_PLACEMENT).as_deref(),
            Some("floating")
        );
        assert_eq!(panel.code.entity_id(), code_id);
        assert_eq!(panel.code.read(cx).value().as_str(), draft);
    });
    scenario.click_cell("A1");
    scenario.enter("37", "enter");
    scenario.with(|editor, _| {
        assert_eq!(
            editor.current_sheet().unwrap().1.cell(0, 0).unwrap().value,
            ibis_doc_model::CellValue::Number(37.)
        );
        assert!(editor.wb().panels.vba_inspector.as_ref().unwrap().open);
    });
    button_probe::click(&mut scenario, "vba-inspector-close");
    scenario.settle();
    scenario.with(|editor, _| {
        let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
        assert!(!panel.open);
        assert!(panel.live.is_none());
    });
    scenario.key("alt-f11");
    scenario.settle();
    scenario.with(|editor, cx| {
        let panel = editor.wb().panels.vba_inspector.as_ref().unwrap();
        assert!(panel.open);
        assert_eq!(panel.code.entity_id(), code_id);
        assert_eq!(panel.code.read(cx).value().as_str(), draft);
    });
}
