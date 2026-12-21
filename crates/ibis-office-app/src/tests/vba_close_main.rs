// SPDX-License-Identifier: AGPL-3.0-only

#[path = "shell/vba_close.rs"]
mod vba_close;

fn main() {
    ibis_office_app::register_hooks();
    std::process::exit(ibis_office_shell::scenario::run(
        &std::env::args().skip(1).collect::<Vec<_>>(),
        || {
            vec![(
                "xlsx::workbook_close_veto_preserves_the_project",
                vba_close::workbook_close_veto_preserves_the_project,
            )]
        },
        Vec::new,
    ));
}
