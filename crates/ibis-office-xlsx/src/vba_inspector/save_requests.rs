// SPDX-License-Identifier: AGPL-3.0-only

//! Carry out `ThisWorkbook.Save` / `SaveAs` requests left by a macro the user
//! ran, through the editor's own save (BeforeSave, signatures, passwords,
//! backups and the atomic replacement), once the macro has returned.

use gpui_kit::*;

use crate::ext::*;
use crate::shell::editor::SlideEditor;
use crate::vba_host::workbook_save::{VbaSaveRequest, VbaSaveRequests};

#[ibis_office_macros::editor_ext(VbaSaveRequestExt)]
impl SlideEditor {
    /// The requests shared with a macro about to run; accepted until `finish_vba_save_requests`.
    pub(crate) fn begin_vba_save_requests(&mut self) -> VbaSaveRequests {
        let requests = self.wb().panels.vba_save_requests.clone();
        requests.begin();
        requests
    }

    /// The macro returned: save as it asked. A macro that failed leaves its request unused.
    pub(crate) fn finish_vba_save_requests(
        &mut self,
        completed: bool,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let request = self.wb().panels.vba_save_requests.finish();
        let print = self.wb().panels.vba_save_requests.take_print();
        if !completed {
            return;
        }
        if let Some(print) = print {
            self.print_for_vba(print, window, cx);
        }
        if self.is_read_only() {
            return;
        }
        match request {
            None => {}
            Some(VbaSaveRequest::Save) => self.save(&crate::shell::actions::Save, window, cx),
            #[cfg(not(target_family = "wasm"))]
            Some(VbaSaveRequest::SaveAs(path)) => self.save_new_user_path(path, window, cx),
            #[cfg(target_family = "wasm")]
            Some(VbaSaveRequest::SaveAs(_)) => self.save(&crate::shell::actions::Save, window, cx),
        }
    }

    /// `PrintOut` / `PrintPreview`: ファイル > 印刷 of the sheet or the whole workbook.
    fn print_for_vba(
        &mut self,
        request: crate::vba_host::print_out::VbaPrintRequest,
        window: &mut Window,
        cx: &mut Context<Self>,
    ) {
        let previous = self.print_what();
        match request.sheet {
            Some(sheet) => {
                if self.presentation().slide_index(sheet).is_none() {
                    return;
                }
                if self.current_slide != sheet {
                    self.select_slide(sheet, window, cx);
                }
                if self.current_slide != sheet {
                    return;
                }
                self.set_print_what(crate::print::PrintWhat::ActiveSheet, cx);
            }
            None => self.set_print_what(crate::print::PrintWhat::EntireWorkbook, cx),
        }
        if request.preview {
            // The print settings stay open on the chosen scope for the user to print.
            self.print(window, cx);
        } else {
            self.print_now(window, cx);
            self.set_print_what(previous, cx);
        }
    }
}
