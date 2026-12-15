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
        if !completed || self.is_read_only() {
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
}
