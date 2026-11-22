// SPDX-License-Identifier: AGPL-3.0-only

//! Read MS-OVBA project references without resolving paths or loading libraries.

use std::io::Cursor;

use super::{MAX_DIRECTORY_BYTES, decompress, read_stream};

pub(super) fn inspect(bytes: &[u8]) -> Result<Vec<String>, String> {
    let mut file =
        cfb::CompoundFile::open(Cursor::new(bytes)).map_err(|error| error.to_string())?;
    let compressed = read_stream(&mut file, "/VBA/dir", MAX_DIRECTORY_BYTES)?;
    let directory = decompress(&compressed, MAX_DIRECTORY_BYTES)?;
    read_references(&directory).ok_or_else(|| "Invalid or unsupported VBA reference records".into())
}

struct Records<'a>(&'a [u8]);

impl<'a> Records<'a> {
    fn take(&mut self, count: usize) -> Option<&'a [u8]> {
        let (bytes, rest) = self.0.split_at_checked(count)?;
        self.0 = rest;
        Some(bytes)
    }

    fn id(&self) -> Option<u16> {
        Some(u16::from_le_bytes(*self.0.first_chunk()?))
    }

    fn length_prefixed(&mut self) -> Option<&'a [u8]> {
        let count = u32::from_le_bytes(self.take(4)?.try_into().ok()?);
        self.take(count as usize)
    }

    fn record(&mut self, id: u16) -> Option<&'a [u8]> {
        if self.id()? != id {
            return None;
        }
        self.take(2)?;
        self.length_prefixed()
    }

    fn name(&mut self) -> Option<Option<String>> {
        if self.id()? != 0x16 {
            return Some(None);
        }
        self.record(0x16)?;
        let mut units = self.record(0x3e)?.chunks_exact(2);
        if !units.remainder().is_empty() {
            return None;
        }
        let name = String::from_utf16(
            &units
                .by_ref()
                .map(|unit| u16::from_le_bytes([unit[0], unit[1]]))
                .collect::<Vec<_>>(),
        )
        .ok()?;
        Some(Some(name))
    }
}

fn read_references(directory: &[u8]) -> Option<Vec<String>> {
    let mut records = Records(directory);
    records.record(0x01)?; // PROJECTSYSKIND
    if records.id()? == 0x4a {
        records.record(0x4a)?; // PROJECTCOMPATVERSION
    }
    records.record(0x02)?;
    records.record(0x14)?;
    let code_page = u16::from_le_bytes(records.record(0x03)?.try_into().ok()?);
    let encoding = codepage::to_encoding(code_page)?;
    for id in [0x04, 0x05, 0x40, 0x06, 0x3d, 0x07, 0x08] {
        records.record(id)?;
    }
    // PROJECTVERSION has a four-byte reserved field, not a payload length.
    if records.id()? != 0x09 {
        return None;
    }
    records.take(12)?;
    if records.id()? == 0x0c {
        records.record(0x0c)?;
        records.record(0x3c)?;
    }

    let decode = |bytes| {
        let (text, invalid) = encoding.decode_without_bom_handling(bytes);
        (!invalid && !text.contains('\0')).then(|| text.into_owned())
    };
    let mut references = Vec::new();
    while records.id()? != 0x0f {
        if references.len() >= 256 {
            return None;
        }
        let name = records.name()?;
        let kind = records.id()?;
        let original = if kind == 0x33 {
            Some(decode(records.record(0x33)?)?)
        } else {
            None
        };
        let kind = records.id()?;
        records.take(6)?; // Record ID and an advisory total size.
        let identifier = match kind {
            0x0d if original.is_none() => {
                let library = records.length_prefixed()?;
                records.take(6)?;
                decode(library)?
            }
            0x0e if original.is_none() => {
                let absolute = decode(records.length_prefixed()?)?;
                let relative = decode(records.length_prefixed()?)?;
                let major = u32::from_le_bytes(records.take(4)?.try_into().ok()?);
                let minor = u16::from_le_bytes(records.take(2)?.try_into().ok()?);
                format!("{absolute}  ({relative}, {major}.{minor})")
            }
            0x2f => {
                records.length_prefixed()?;
                records.take(6)?;
                let extended_name = records.name()?;
                if records.id()? != 0x30 {
                    return None;
                }
                records.take(6)?;
                let extended = decode(records.length_prefixed()?)?;
                records.take(26)?;
                let identity = original.unwrap_or(extended);
                if let (None, Some(extended_name)) = (&name, extended_name) {
                    references.push(format!("{extended_name}: {identity}"));
                    continue;
                }
                identity
            }
            _ => return None,
        };
        references.push(name.map_or_else(
            || identifier.clone(),
            |name| format!("{name}: {identifier}"),
        ));
    }
    Some(references)
}

#[cfg(test)]
mod tests {
    use super::read_references;

    #[test]
    #[ignore = "requires an Excel-authored VBA workbook"]
    fn reads_reference_names_and_library_identifiers_from_excel() {
        let path = std::env::var_os("IBIS_VBA_INSPECT_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let project = workbook
            .source
            .workbook_vba_project(super::super::MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let references = super::inspect(&project).unwrap();
        assert!(
            references.iter().any(|entry| {
                entry
                    .to_ascii_uppercase()
                    .contains("{000204EF-0000-0000-C000-000000000046}")
            }),
            "{references:?}"
        );
    }

    #[test]
    #[ignore = "requires an Excel-authored workbook with a UserForm"]
    fn reads_forms_library_from_excel() {
        let path = std::env::var_os("IBIS_VBA_FORM_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let project = workbook
            .source
            .workbook_vba_project(super::super::MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let references = super::inspect(&project).unwrap();
        assert!(
            references.iter().any(|entry| entry.starts_with("MSForms:")),
            "{references:?}"
        );
    }

    #[test]
    fn rejects_truncated_directory_records() {
        for bytes in [vec![], vec![1, 0, 0xff, 0xff, 0xff, 0xff]] {
            assert!(read_references(&bytes).is_none());
        }
    }
}
