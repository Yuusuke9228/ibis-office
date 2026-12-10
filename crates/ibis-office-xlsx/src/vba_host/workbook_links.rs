// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::BTreeSet;
use std::path::Path;

use ibis_doc_model::{Command, ExternalBook, SheetCommand};
use ibis_vba::{HostError, Value, VbaArray};

use super::{MAX_RANGE_OBJECTS, WorksheetHost, range_geometry_argument};

pub(super) const EXCEL_LINKS: i32 = 1;

fn link_type(value: Option<&Value>) -> Result<(), HostError> {
    match range_geometry_argument(value)? {
        None | Some(1) => Ok(()),
        _ => Err(HostError::new(
            1004,
            "Only Excel workbook links are supported",
        )),
    }
}

fn link_name(workbook: Option<&str>, link: &ExternalBook) -> String {
    let folder = workbook.and_then(|path| Path::new(path).parent());
    ibis_formats::link_path(&link.path, folder).map_or_else(
        || ibis_formats::link_display(&link.path),
        |path| path.to_string_lossy().into_owned(),
    )
}

fn matches_link(workbook: Option<&str>, link: &ExternalBook, name: &str) -> bool {
    !link.broken
        && !link.path.is_empty()
        && (name.eq_ignore_ascii_case(&link.name)
            || name == link.path
            || name == link_name(workbook, link))
}

pub(super) fn read_link_workbook(
    workbook: Option<&str>,
    source: &str,
) -> Result<Vec<u8>, HostError> {
    #[cfg(not(target_family = "wasm"))]
    {
        let folder = workbook.and_then(|path| Path::new(path).parent());
        let path = ibis_formats::link_path(source, folder).ok_or_else(|| {
            HostError::new(
                70,
                "Save the workbook before reading an external workbook link",
            )
        })?;
        super::workbook_input::read_workbook_link(workbook, &path.to_string_lossy())
    }
    #[cfg(target_family = "wasm")]
    {
        let _ = (workbook, source);
        Err(HostError::new(
            1004,
            "Local workbook links cannot be refreshed in the browser",
        ))
    }
}

impl WorksheetHost<'_> {
    pub(super) fn workbook_break_link(
        &mut self,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > 2 {
            return Err(HostError::new(
                450,
                "Workbook.BreakLink takes exactly two arguments",
            ));
        }
        let [name, kind] = arguments else {
            return Err(HostError::new(
                449,
                "Workbook.BreakLink requires Name and Type",
            ));
        };
        if arguments.contains(&Value::Missing) {
            return Err(HostError::new(
                449,
                "Workbook.BreakLink requires Name and Type",
            ));
        }
        let Value::Text(name) = name else {
            return Err(HostError::new(
                13,
                "Workbook.BreakLink requires one link name",
            ));
        };
        link_type(Some(kind))?;
        let index = self
            .staged
            .presentation()
            .workbook
            .as_ref()
            .and_then(|workbook| {
                workbook
                    .external_books
                    .iter()
                    .position(|link| matches_link(self.book_path.as_deref(), link, name))
            })
            .ok_or_else(|| HostError::new(1004, "External workbook link was not found"))?;
        self.execute_recalculating(SheetCommand::BreakExternalLink { index })?;
        Ok(Some(Value::Empty))
    }

    pub(super) fn workbook_link_sources(
        &self,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > 1 {
            return Err(HostError::new(
                450,
                "Workbook.LinkSources takes at most one argument",
            ));
        }
        link_type(arguments.first())?;
        let names: Vec<_> = self
            .staged
            .presentation()
            .workbook
            .iter()
            .flat_map(|book| &book.external_books)
            .filter(|link| !link.broken && !link.path.is_empty())
            .map(|link| Value::Text(link_name(self.book_path.as_deref(), link)))
            .collect();
        if names.is_empty() {
            return Ok(Some(Value::Empty));
        }
        if names.len() > MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "VBA workbook link count limit exceeded"));
        }
        let bounds = vec![(1, names.len() as i32)];
        let array = VbaArray::from_automation_values(bounds, names)
            .ok_or_else(|| HostError::new(1004, "Cannot enumerate workbook links"))?;
        Ok(Some(Value::Array(Box::new(array))))
    }

    pub(super) fn workbook_update_link(
        &mut self,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.len() > 2 {
            return Err(HostError::new(
                450,
                "Workbook.UpdateLink takes at most two arguments",
            ));
        }
        link_type(arguments.get(1))?;
        let workbook = self
            .staged
            .presentation()
            .workbook
            .as_ref()
            .ok_or_else(|| HostError::new(1004, "Workbook links are unavailable"))?;
        let links: Vec<_> = workbook
            .external_books
            .iter()
            .enumerate()
            .filter(|(_, link)| !link.broken && !link.path.is_empty())
            .collect();
        let invalid = || HostError::new(1004, "External workbook link was not found");
        let find_link = |name: &str| {
            links
                .iter()
                .find(|(_, link)| matches_link(self.book_path.as_deref(), link, name))
                .map(|(index, _)| *index)
                .ok_or_else(invalid)
        };
        let selected: BTreeSet<_> = match arguments.first() {
            None | Some(Value::Missing | Value::Empty) => {
                links.iter().map(|(index, _)| *index).collect()
            }
            Some(Value::Text(name)) => BTreeSet::from([find_link(name)?]),
            Some(Value::Array(names)) => {
                let [(first, last)] = names.bounds() else {
                    return Err(invalid());
                };
                if i64::from(*last) - i64::from(*first) + 1 > MAX_RANGE_OBJECTS as i64 {
                    return Err(HostError::new(28, "VBA workbook link count limit exceeded"));
                }
                (*first..=*last)
                    .map(|index| match names.value_at(&[index]) {
                        Some(Value::Text(name)) => find_link(&name),
                        _ => Err(HostError::new(
                            13,
                            "Workbook.UpdateLink expects workbook link names",
                        )),
                    })
                    .collect::<Result<_, _>>()?
            }
            _ => {
                return Err(HostError::new(
                    13,
                    "Workbook.UpdateLink expects workbook link names",
                ));
            }
        };
        let mut commands = Vec::new();
        for index in selected {
            let link = &workbook.external_books[index];
            let bytes = read_link_workbook(self.book_path.as_deref(), &link.path)?;
            let sheets = ibis_formats::refreshed_sheets(link, &bytes)
                .map_err(|error| HostError::new(1004, error.to_string()))?;
            if link.sheets != sheets {
                commands.push(Command::Sheet(SheetCommand::RefreshExternalBook {
                    index,
                    sheets,
                }));
            }
        }
        if !commands.is_empty() {
            let (result, calculated) =
                ibis_doc_model::sheet_command::observe_sheet_calculations(|| {
                    self.staged.execute(commands.clone())
                });
            result.map_err(|error| HostError::new(1004, error.to_string()))?;
            self.commands.extend(commands);
            for sheet in calculated {
                self.queue_calculation(sheet)?;
            }
        }
        Ok(Some(Value::Empty))
    }
}
