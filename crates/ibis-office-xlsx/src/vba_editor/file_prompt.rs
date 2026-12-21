// SPDX-License-Identifier: AGPL-3.0-only

//! The platform file chooser for a macro's `GetOpenFilename`,
//! `GetSaveAsFilename` or `FileDialog.Show`; the macro waits on `response`.

use std::path::PathBuf;
use std::sync::mpsc::Sender;

use gpui_kit::*;

use crate::vba_host::file_dialog::{FileDialogKind, FileDialogRequest};

pub(crate) fn present(
    request: FileDialogRequest,
    response: Sender<Result<Option<Vec<PathBuf>>, String>>,
    cx: &mut App,
) {
    #[cfg(not(target_family = "wasm"))]
    {
        if request.kind == FileDialogKind::Save {
            let directory = request
                .directory
                .clone()
                .or_else(|| std::env::current_dir().ok())
                .unwrap_or_default();
            let mut formats: Vec<SaveFormat> = request
                .filters
                .iter()
                .filter(|filter| !filter.extensions.is_empty())
                .map(|filter| SaveFormat {
                    label: filter.description.clone().into(),
                    extensions: filter.extensions.clone(),
                })
                .collect();
            // The chosen filter's format comes first: the dialog starts on it.
            if let Some(chosen) = request.filters.get(request.filter)
                && let Some(position) = formats
                    .iter()
                    .position(|format| format.extensions == chosen.extensions)
            {
                let format = formats.remove(position);
                formats.insert(0, format);
            }
            let picked = cx.prompt_for_new_path_with_formats(
                &directory,
                request.suggested_name.as_deref(),
                &formats,
            );
            cx.background_spawn(async move {
                let answer = picked
                    .await
                    .map_err(|error| error.to_string())
                    .and_then(|result| result.map_err(|error| error.to_string()));
                let _ = response.send(answer.map(|paths| paths.map(|path| vec![path])));
            })
            .detach();
            return;
        }
        let picked = cx.prompt_for_paths(PathPromptOptions {
            files: request.kind == FileDialogKind::Open,
            directories: request.kind == FileDialogKind::Folder,
            filters: { let extensions: Vec<String> = if request.kind == FileDialogKind::Open {
                request.extensions()
            } else {
                Vec::new()
            }; if extensions.is_empty() { Vec::new() } else { vec![gpui_kit::PathFilter { label: extensions.join(", ").into(), extensions }] } },
            multiple: request.multiple,
            prompt: request
                .button
                .clone()
                .or_else(|| request.title.clone())
                .map(Into::into),
        });
        cx.background_spawn(async move {
            let answer = picked
                .await
                .map_err(|error| error.to_string())
                .and_then(|result| result.map_err(|error| error.to_string()));
            let _ = response.send(answer);
        })
        .detach();
    }
    #[cfg(target_family = "wasm")]
    {
        let _ = (request, cx);
        let _ = response.send(Err("Native file chooser unavailable".into()));
    }
}
