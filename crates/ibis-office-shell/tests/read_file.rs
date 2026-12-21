// SPDX-License-Identifier: AGPL-3.0-only

#![cfg(target_os = "macos")]

#[test]
fn reads_a_workbook_from_a_small_stack_background_thread() {
    ibis_office_shell::app_hooks::register(ibis_office_shell::app_hooks::AppHooks {
        app_init: |_| {},
        drivers: &[],
    });
    let path = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../ibis-formats/tests/fixtures/ods_features.xlsx");
    let loaded = std::thread::Builder::new()
        .stack_size(512 * 1024)
        .spawn(move || ibis_office_shell::read_file::read_file(&path))
        .unwrap()
        .join()
        .unwrap()
        .unwrap();
    assert!(!loaded.presentation.slides.is_empty());
    assert_eq!(
        ibis_formats::Kind::of(&loaded.presentation),
        ibis_formats::Kind::Workbook,
    );
}
