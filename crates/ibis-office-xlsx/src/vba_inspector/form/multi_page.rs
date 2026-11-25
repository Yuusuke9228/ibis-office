// SPDX-License-Identifier: AGPL-3.0-only

use std::{
    collections::BTreeSet,
    io::{Read, Seek},
    path::Path,
};

use crate::vba_host::{ControlKind, FormTabStrip, RuntimeControl};

use super::super::{MAX_DIRECTORY_BYTES, read_stream};
use super::{
    FormDesign, Reader, Site, SiteNamespace, encode_size, invalid, new_site, persisted_record,
    tab_strip,
};

const DEFAULT_PAGES: [&str; 2] = ["Page1", "Page2"];

pub(in crate::vba_inspector) struct ContainerStreams {
    pub design: Vec<u8>,
    pub objects: Vec<u8>,
    pub properties: Vec<u8>,
    pub page_ids: [u32; 2],
    pub page_design: Vec<u8>,
}

pub(in crate::vba_inspector) fn new_container(id: u32) -> Result<ContainerStreams, String> {
    let strip_id = id + 1;
    let page_ids = [id + 2, id + 3];
    let size = encode_size(144., 108.)?;
    let objects = tab_strip::new_control(size, DEFAULT_PAGES, ["Tab1", "Tab2"])?;
    // The internal TabStrip is unnamed. Page sites use the cached Form class
    // and are storage-backed, just as the surrounding MultiPage site is.
    let mut strip_site = Vec::new();
    let strip_site_fields = (1u32 << 2) | (1 << 5) | (1 << 6) | (1 << 7) | (1 << 8);
    for field in [strip_site_fields, strip_id, objects.len() as u32] {
        strip_site.extend(field.to_le_bytes());
    }
    strip_site.extend([0, 0, 18, 0]);
    strip_site.extend([0; 8]);
    let mut sites = vec![0, 0x83, 1, 0];
    sites.extend(persisted_record(0, &strip_site)?);
    let page_flags = (1 << 18) | (1 << 5) | 1;
    for (index, (id, name)) in page_ids.into_iter().zip(DEFAULT_PAGES).enumerate() {
        sites.extend(new_site(
            name,
            id,
            index as i16 + 1,
            7,
            page_flags | if index == 0 { 2 } else { 0 },
            None,
            [53, 556],
        )?);
    }
    let design = new_layout(size, Some(page_ids[1]), 3, &sites)?;
    let page_design = new_layout(encode_size(141., 90.)?, None, 0, &[])?;
    let mut properties = persisted_record(0x0200, &[0; 4])?.repeat(3);
    let mut metadata = Vec::new();
    for field in [6u32, page_ids.len() as u32, strip_id] {
        metadata.extend(field.to_le_bytes());
    }
    properties.extend(persisted_record(0x0200, &metadata)?);
    for id in page_ids {
        properties.extend(id.to_le_bytes());
    }
    Ok(ContainerStreams {
        design,
        objects,
        properties,
        page_ids,
        page_design,
    })
}

fn new_layout(
    size: [u8; 8],
    highest_id: Option<u32>,
    count: u32,
    sites: &[u8],
) -> Result<Vec<u8>, String> {
    let mut mask = (1u32 << 6) | (1 << 10) | (1 << 11) | (1 << 27);
    if highest_id.is_some() {
        mask |= 1 << 3;
    }
    let mut body = mask.to_le_bytes().to_vec();
    if let Some(id) = highest_id {
        body.extend(id.to_le_bytes());
    }
    body.extend(0x8004u32.to_le_bytes()); // Enabled, without a ClassTable.
    body.extend(32_000u32.to_le_bytes());
    body.extend(size);
    body.extend([0; 8]); // Logical size follows displayed size.
    let mut layout = persisted_record(0x0400, &body)?;
    layout.extend(count.to_le_bytes());
    layout.extend((sites.len() as u32).to_le_bytes());
    layout.extend_from_slice(sites);
    Ok(layout)
}

pub(super) struct Design {
    pages: Vec<Page>,
    outer_design: FormDesign,
    outer_objects: Vec<u8>,
    max_nested_id: u32,
    tabs: FormTabStrip,
    width: f64,
    height: f64,
    enabled: bool,
}

pub(super) struct Page {
    pub id: u32,
    pub design: FormDesign,
    pub objects: Vec<u8>,
}

impl Design {
    pub(super) fn collect_site_namespace(
        &self,
        namespace: &mut SiteNamespace,
        except: Option<&Site>,
    ) -> Result<(), String> {
        let (_, _, stored_next) = super::site_id_layout(&self.outer_design.bytes);
        namespace.max_id = namespace
            .max_id
            .max(self.max_nested_id)
            .max(stored_next.saturating_sub(1));
        for page in &self.pages {
            page.design.collect_site_namespace(namespace, except)?;
        }
        Ok(())
    }

    pub(super) fn pages(&self) -> impl Iterator<Item = (&Page, &str)> {
        self.pages
            .iter()
            .zip(&self.tabs.items)
            .map(|(page, tab)| (page, tab.name.as_str()))
    }

    pub(super) fn outer_design(&self) -> &FormDesign {
        &self.outer_design
    }

    pub(super) fn page_caption(&self, page_id: u32) -> Option<&str> {
        let index = self.pages.iter().position(|page| page.id == page_id)?;
        Some(self.tabs.items.get(index)?.caption.as_str())
    }

    pub(super) fn set_page_caption(
        &self,
        page_id: u32,
        caption: &str,
    ) -> Result<(Vec<u8>, Vec<u8>), String> {
        let index = self
            .pages
            .iter()
            .position(|page| page.id == page_id)
            .ok_or("The selected MultiPage Page is missing")?;
        let mut strip_sites = self
            .outer_design
            .sites
            .iter()
            .enumerate()
            .filter(|(_, site)| site.kind == 18 && site.streamed);
        let (site, _) = strip_sites
            .next()
            .filter(|_| strip_sites.next().is_none())
            .ok_or("The MultiPage has no unique internal TabStrip")?;
        self.outer_design
            .set_tab_caption(&self.outer_objects, site, index, caption)
    }

    pub(super) fn load<R: Read + Seek>(
        file: &mut cfb::CompoundFile<R>,
        storage: &Path,
        depth: usize,
    ) -> Result<Self, String> {
        if depth >= 16 {
            return Err("UserForm nesting limit exceeded".into());
        }
        let form = FormDesign::read(read_stream(file, storage.join("f"), MAX_DIRECTORY_BYTES)?)?;
        let objects = read_stream(file, storage.join("o"), MAX_DIRECTORY_BYTES)?;
        let mut stream = Reader::new(&objects);
        let mut strip = None;
        for site in &form.sites {
            let object = stream.take(site.object_length)?;
            if site.kind == 18 && !object.is_empty() {
                if strip.is_some() {
                    return Err(invalid());
                }
                strip = Some(tab_strip::read(object)?);
            }
        }
        let (rendering, mut tabs) = strip.ok_or_else(invalid)?;
        let extension = read_stream(file, storage.join("x"), MAX_DIRECTORY_BYTES)?;
        let ids = page_ids(&extension, tabs.items.len())?;
        let max_nested_id = form
            .sites
            .iter()
            .map(|site| site.id)
            .chain(ids.iter().copied())
            .max()
            .unwrap_or_default();
        let mut pages = Vec::with_capacity(ids.len());
        for (id, tab) in ids.into_iter().zip(&mut tabs.items) {
            // Excel stores the VBA-facing Page.Name on the Page site. Its
            // internal TabStrip can give the same page a different tab name.
            if let Some(site) = form.sites.iter().find(|site| {
                site.id == id && site.kind == 7 && !site.streamed && !site.name.is_empty()
            }) {
                tab.name.clone_from(&site.name);
            }
            let page = storage.join(format!("i{id:02}"));
            let mut design =
                FormDesign::read(read_stream(file, page.join("f"), MAX_DIRECTORY_BYTES)?)?;
            let objects = if file.is_stream(page.join("o")) {
                read_stream(file, page.join("o"), MAX_DIRECTORY_BYTES)?
            } else {
                Vec::new()
            };
            design.load_frames(file, &page, depth + 1);
            pages.push(Page {
                id,
                design,
                objects,
            });
        }
        let size = (form.width.max(rendering.3), form.height.max(rendering.4));
        Ok(Self {
            pages,
            outer_design: form,
            outer_objects: objects,
            max_nested_id,
            tabs,
            width: size.0,
            height: size.1,
            enabled: rendering.5,
        })
    }

    pub(super) fn instantiate(
        &self,
        site: &Site,
        parent: Option<usize>,
        left: f64,
        top: f64,
        controls: &mut Vec<RuntimeControl>,
    ) -> Result<(), String> {
        let container = controls.len();
        controls.push(RuntimeControl {
            parent,
            name: site.name.clone(),
            kind: ControlKind::MultiPage,
            caption: String::new(),
            value: String::new(),
            triple_state: false,
            group: String::new(),
            tag: site.tag.clone(),
            tooltip: site.tooltip.clone(),
            list: None,
            editing: Default::default(),
            tab_index: site.tab_index,
            tab_stop: site.tab_stop,
            picture: None,
            tabs: None,
            width: self.width,
            height: self.height,
            left,
            top,
            visible: site.visible,
            enabled: self.enabled,
        });
        let mut tabs = self.tabs.clone();
        for (layout, tab) in self.pages.iter().zip(&mut tabs.items) {
            if controls.len() >= 1024 {
                return Err("UserForm control limit exceeded".into());
            }
            let page = controls.len();
            tab.page = Some(page);
            controls.push(RuntimeControl::page(
                container,
                tab,
                layout.design.width,
                layout.design.height,
            ));
            layout
                .design
                .append_controls(&layout.objects, Some(page), controls)?;
        }
        controls[container].tabs = Some(tabs);
        Ok(())
    }
}

fn page_ids(bytes: &[u8], count: usize) -> Result<Vec<u32>, String> {
    let mut stream = Reader::new(bytes);
    for _ in 0..=count {
        let mut record = stream.record(0x0200)?;
        let (mask, _) = record.fields(&[0, 4, 4])?;
        if mask & 1 != 0 || record.cursor != record.bytes.len() {
            return Err(invalid());
        }
    }
    let mut properties = stream.record(0x0200)?;
    let (mask, values) = properties.fields(&[0, 4, 4, 4])?;
    if mask & 1 != 0 || properties.cursor != properties.bytes.len() || values[1] as usize != count {
        return Err(invalid());
    }
    let mut unique = BTreeSet::new();
    let mut ids = Vec::with_capacity(count);
    for _ in 0..count {
        let id = stream.packed_word(4)?;
        if !unique.insert(id) {
            return Err(invalid());
        }
        ids.push(id);
    }
    if stream.cursor != bytes.len() {
        return Err(invalid());
    }
    Ok(ids)
}

#[cfg(test)]
mod tests {
    use std::io::{Cursor, Write};

    use ibis_doc_model::Document;

    use super::*;
    use crate::vba_host::WorkbookMacro;

    fn form(name: &[u8; 4], kind: u16, object_size: usize) -> Vec<u8> {
        let mut bytes = vec![0, 4, 4, 0, 0, 0, 0, 0, 0, 0];
        bytes.extend(1u32.to_le_bytes());
        bytes.extend(32u32.to_le_bytes());
        bytes.extend([0, 1, 0, 0, 0, 0, 24, 0]);
        for value in [0xa5u32, 0x8000_0004, 7, object_size as u32] {
            bytes.extend(value.to_le_bytes());
        }
        bytes.extend(kind.to_le_bytes());
        bytes.extend([0, 0]);
        bytes.extend(name);
        bytes
    }

    fn tab_strip() -> Vec<u8> {
        let mut data = Vec::new();
        let mask = 1u32 | (1 << 4) | (1 << 5) | (1 << 17) | (1 << 19);
        for value in [mask, 0, 16, 24, 5080, 2540] {
            data.extend(value.to_le_bytes());
        }
        for text in ["One", "Two", "Page1", "Page2"] {
            let length = text.len();
            data.extend((0x8000_0000 | length as u32).to_le_bytes());
            data.extend(text.as_bytes());
            data.resize(data.len() + length.next_multiple_of(4) - length, 0);
        }
        let mut bytes = vec![0, 2];
        bytes.extend((data.len() as u16).to_le_bytes());
        bytes.extend(data);
        bytes.extend([0, 2, 4, 0, 0, 0, 0, 0]);
        bytes
    }

    #[test]
    fn resolves_multipage_child_storages_in_x_stream_order() {
        let mut file = cfb::CompoundFile::create(Cursor::new(Vec::new())).unwrap();
        let mut extension = [0, 2, 4, 0, 0, 0, 0, 0].repeat(3);
        extension.extend([0, 2, 12, 0]);
        for value in [6u32, 2, 7, 9, 8] {
            extension.extend(value.to_le_bytes());
        }
        let strip = tab_strip();
        let mut text_box = vec![0, 2, 16, 0];
        for value in [1u32 << 8, 0, 2540, 635] {
            text_box.extend(value.to_le_bytes());
        }
        for (id, child) in [(8, b"Beta"), (9, b"Alfa")] {
            let path = format!("/Form/i07/i{id:02}");
            file.create_storage_all(&path).unwrap();
            file.create_stream(format!("{path}/f"))
                .unwrap()
                .write_all(&form(child, 23, text_box.len()))
                .unwrap();
            file.create_stream(format!("{path}/o"))
                .unwrap()
                .write_all(&text_box)
                .unwrap();
        }
        for (name, bytes) in [
            ("f", form(b"Tabs", 18, strip.len())),
            ("o", strip),
            ("x", extension.clone()),
        ] {
            file.create_stream(format!("/Form/i07/{name}"))
                .unwrap()
                .write_all(&bytes)
                .unwrap();
        }
        let mut outer = form(b"Book", 57, 0);
        outer[2..4].copy_from_slice(&12u16.to_le_bytes());
        outer[4..8].copy_from_slice(&(1u32 << 19).to_le_bytes());
        outer.splice(8..8, [3, 0, 0, 0x80, b'O', b'l', b'd', 0]);
        let mut design = FormDesign::read(outer).unwrap();
        design.load_frames(&mut file, Path::new("/Form"), 0);
        design.rename_caption("新しいフォーム").unwrap();
        let mut runtime = design.instantiate("Form", &[]).unwrap();
        assert_eq!(runtime.caption, "新しいフォーム");
        assert_eq!(runtime.controls.len(), 5);
        assert_eq!(runtime.controls[2].name, "Alfa");
        assert_eq!(runtime.controls[4].name, "Beta");
        assert!(runtime.control_enabled(2));
        assert!(!runtime.control_enabled(4));

        let mut workbook = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = workbook.presentation().slides[0].id;
        let mut runner = WorkbookMacro::load(
            r#"
Option Explicit
Sub Run()
    Dim mp As MSForms.MultiPage, page As MSForms.Page
    Set mp = Me.Book
    Set page = mp.Pages("Page2")
    page.Controls("Beta").Text = "copied"
    Debug.Print mp.Pages.Count, mp.SelectedItem.Caption, page.Index, page.Controls.Count
    mp.Value = 1
    Debug.Print mp.SelectedItem Is page, mp.SelectedItem.Controls(0).Text
End Sub
Sub EditPages()
    Dim mp As MSForms.MultiPage, removed As MSForms.Page, newPage As MSForms.Page, field As MSForms.TextBox
    Set mp = Me.Book
    Set removed = mp.Pages(0)
    Set field = removed.Controls(0)
    mp.Pages.Remove 0
    Set newPage = mp.Pages.Add(Index:=0, Caption:="Added")
    Debug.Print mp.Pages.Count, mp.SelectedItem.Caption, newPage.Name, newPage.Controls.Count
    On Error Resume Next
    Debug.Print removed.Caption
    Debug.Print Err.Number
    Err.Clear
    Debug.Print field.Text
    Debug.Print Err.Number <> 0
    mp.Pages.Clear
    Debug.Print mp.Value, mp.Pages.Count, mp.SelectedItem Is Nothing
End Sub
"#,
        )
        .unwrap();
        let result = runner
            .invoke_form(&mut workbook, worksheet, "Run", &mut runtime, &mut true)
            .unwrap();
        assert_eq!(result.immediate_output, ["2\tOne\t1\t1", "True\tcopied"]);
        assert!(!runtime.control_enabled(2));
        assert!(runtime.control_enabled(4));
        let edited = runner
            .invoke_form(
                &mut workbook,
                worksheet,
                "EditPages",
                &mut runtime,
                &mut true,
            )
            .unwrap();
        assert_eq!(
            edited.immediate_output,
            ["2\tTwo\tPage1\t0", "9", "True", "-1\t0\tTrue"]
        );
        assert!(!runtime.control_enabled(4));

        let duplicate = extension.len() - 4;
        extension[duplicate..].copy_from_slice(&9u32.to_le_bytes());
        assert!(page_ids(&extension, 2).is_err());
    }
}
