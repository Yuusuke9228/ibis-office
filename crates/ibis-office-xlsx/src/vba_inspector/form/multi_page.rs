// SPDX-License-Identifier: AGPL-3.0-only

use std::{
    collections::BTreeSet,
    io::{Read, Seek},
    ops::Range,
    path::Path,
};

use crate::vba_host::{ControlKind, FormTab, FormTabStrip, RuntimeControl};

use super::super::{MAX_DIRECTORY_BYTES, read_stream};
use super::{
    FormDesign, Reader, Site, SiteNamespace, TabOrderDirection, TabPropertyEdit, encode_size,
    invalid, new_site, persisted_record, tab_strip,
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

#[derive(Clone)]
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

#[derive(Clone)]
pub(super) struct Page {
    pub id: u32,
    pub design: FormDesign,
    pub objects: Vec<u8>,
}

pub(in crate::vba_inspector) struct AppendedPage {
    pub id: u32,
    pub design: Vec<u8>,
    pub objects: Vec<u8>,
    pub properties: Vec<u8>,
    pub page_design: Vec<u8>,
}

pub(in crate::vba_inspector) struct RemovedPage {
    pub design: Vec<u8>,
    pub objects: Vec<u8>,
    pub properties: Vec<u8>,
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

    pub(super) fn page_tab(&self, page_id: u32) -> Option<&FormTab> {
        let index = self.pages.iter().position(|page| page.id == page_id)?;
        self.tabs.items.get(index)
    }

    pub(super) fn page_transition(&self, page_id: u32) -> Option<(u8, u16)> {
        let index = self.pages.iter().position(|page| page.id == page_id)?;
        let tab = self.tabs.items.get(index)?;
        Some((tab.transition_effect, tab.transition_period))
    }

    pub(super) fn set_page_transition(
        &self,
        properties: &[u8],
        page_id: u32,
        effect: u8,
        period: u16,
    ) -> Result<Vec<u8>, String> {
        let index = self
            .pages
            .iter()
            .position(|page| page.id == page_id)
            .ok_or("The selected MultiPage Page is missing")?;
        let (_, strip) = self.internal_tab_strip()?;
        let mapping = read_page_properties(properties, self.pages.len())?;
        if mapping.strip_id != strip.id
            || !mapping
                .ids
                .iter()
                .copied()
                .eq(self.pages.iter().map(|page| page.id))
        {
            return Err(invalid());
        }
        set_page_transition(properties, mapping, index, effect, period)
    }

    pub(super) fn set_page_property(
        &self,
        page_id: u32,
        edit: &TabPropertyEdit,
    ) -> Result<(Vec<u8>, Vec<u8>), String> {
        let index = self
            .pages
            .iter()
            .position(|page| page.id == page_id)
            .ok_or("The selected MultiPage Page is missing")?;
        let (site, _) = self.internal_tab_strip()?;
        self.outer_design
            .set_tab_property(&self.outer_objects, site, index, edit)
    }

    pub(super) fn flags_editable(&self) -> bool {
        self.internal_tab_strip().is_ok_and(|(index, _)| {
            self.outer_design.tab_flags_editable(&self.outer_objects, index)
        })
    }

    fn internal_tab_strip(&self) -> Result<(usize, &Site), String> {
        let mut strip_sites = self
            .outer_design
            .sites
            .iter()
            .enumerate()
            .filter(|(_, site)| site.kind == 18 && site.streamed);
        strip_sites
            .next()
            .filter(|_| strip_sites.next().is_none())
            .ok_or_else(|| "The MultiPage has no unique internal TabStrip".into())
    }

    pub(super) fn font(&self) -> Option<crate::vba_host::form_fonts::FormFont> {
        let (index, _) = self.internal_tab_strip().ok()?;
        self.outer_design.control_font(&self.outer_objects, index)
    }

    pub(super) fn edit_font(
        &self,
        family: &str,
        height_twips: u32,
    ) -> Result<(Vec<u8>, Vec<u8>), String> {
        let (index, site) = self.internal_tab_strip()?;
        let (range, size_offset) = self
            .outer_design
            .stored_object_with_size(&self.outer_objects, index)?;
        let object = super::write_control_font(
            &self.outer_objects[range.clone()],
            site.kind,
            family,
            height_twips,
        )?;
        self.outer_design.replace_streamed_object(&self.outer_objects, range, size_offset, &object)
    }

    pub(super) fn append_page(
        &self,
        properties: &[u8],
        namespace: &SiteNamespace,
        id: u32,
    ) -> Result<AppendedPage, String> {
        let (strip_index, strip_site) = self.internal_tab_strip()?;
        let (range, size_offset) = self
            .outer_design
            .stored_object_with_size(&self.outer_objects, strip_index)?;
        let previous = &self.outer_objects[range.clone()];
        let (_, strip) = tab_strip::read(previous)?;
        let mapping = read_page_properties(properties, self.pages.len())?;
        if !mapping
            .ids
            .iter()
            .copied()
            .eq(self.pages.iter().map(|page| page.id))
        {
            return Err(invalid());
        }
        let first_page = self
            .pages
            .first()
            .ok_or("The MultiPage has no Page template")?;
        let first_site = self
            .outer_design
            .sites
            .iter()
            .find(|site| site.id == first_page.id && site.kind == 7 && !site.streamed)
            .ok_or_else(invalid)?;
        let position = first_site.position.ok_or_else(invalid)?;
        let position = self
            .outer_design
            .bytes
            .get(position..position + 8)
            .ok_or_else(invalid)?;
        let position = [
            i32::from_le_bytes(position[..4].try_into().unwrap()),
            i32::from_le_bytes(position[4..].try_into().unwrap()),
        ];
        let (name, tab_name) = (1..=1024)
            .map(|index| (format!("Page{index}"), format!("Tab{index}")))
            .find(|(name, tab)| {
                !namespace.names.contains(&name.to_ascii_lowercase())
                    && !self
                        .tabs
                        .items
                        .iter()
                        .any(|page| page.name.eq_ignore_ascii_case(name))
                    && !strip
                        .items
                        .iter()
                        .any(|item| item.name.eq_ignore_ascii_case(tab))
            })
            .ok_or("No free UserForm Page name")?;
        let index = self
            .outer_design
            .sites
            .iter()
            .map(|site| site.tab_index)
            .max()
            .unwrap_or(-1)
            .max(-1)
            .checked_add(1)
            .ok_or("No free UserForm tab index")?;
        let site = new_site(
            &name,
            id,
            index,
            7,
            (1 << 18) | (1 << 5) | 1,
            None,
            position,
        )?;
        let updated_strip = tab_strip::append_tab(previous, &tab_name, &name)?;
        let (design, objects) = self.outer_design.replace_streamed_object(
            &self.outer_objects,
            range,
            size_offset,
            &updated_strip,
        )?;
        let outer = FormDesign::read(design)?;
        let mut prefix = outer.bytes[..outer.site_data.start].to_vec();
        if super::allocate_site_id(&mut prefix, namespace.max_id, 1)? != id {
            return Err(invalid());
        }
        let design = outer.append_site_record(prefix, &site)?;
        let verified = FormDesign::read(design.clone())?;
        if !verified.sites.last().is_some_and(|site| {
            site.id == id && site.name == name && site.kind == 7 && !site.streamed
        }) || verified.sites.len() != self.outer_design.sites.len() + 1
        {
            return Err(invalid());
        }
        verified.check_object_length(&objects)?;
        Ok(AppendedPage {
            id,
            design,
            objects,
            properties: append_page_properties(properties, &mapping, strip_site.id, id)?,
            page_design: new_layout(
                encode_size(first_page.design.width, first_page.design.height)?,
                None,
                0,
                &[],
            )?,
        })
    }

    pub(super) fn move_page(
        &self,
        properties: &[u8],
        page_id: u32,
        direction: TabOrderDirection,
    ) -> Result<(Vec<u8>, Vec<u8>), String> {
        let index = self
            .pages
            .iter()
            .position(|page| page.id == page_id)
            .ok_or("The selected MultiPage Page is missing")?;
        let (first, second) = match direction {
            TabOrderDirection::Earlier if index > 0 => (index - 1, index),
            TabOrderDirection::Later if index + 1 < self.pages.len() => (index, index + 1),
            _ => return Err("The Page is already at that end of the MultiPage".into()),
        };
        let (strip_index, strip_site) = self.internal_tab_strip()?;
        let range = self
            .outer_design
            .streamed_object(&self.outer_objects, strip_index)?;
        let updated = tab_strip::swap_tabs(&self.outer_objects[range.clone()], first, second)?;
        let mapping = read_page_properties(properties, self.pages.len())?;
        if mapping.strip_id != strip_site.id
            || !mapping
                .ids
                .iter()
                .copied()
                .eq(self.pages.iter().map(|page| page.id))
            || updated.len() != range.len()
        {
            return Err(invalid());
        }
        // Page order is persisted in the TabStrip and x stream. Swapping equal
        // total-length records leaves the Site records and Page storages intact.
        let mut objects = self.outer_objects.clone();
        objects[range].copy_from_slice(&updated);
        Ok((
            objects,
            swap_page_properties(properties, mapping, first, second)?,
        ))
    }

    pub(super) fn can_remove_page(&self, id: u32) -> bool {
        self.pages.len() > 1
            && self.pages.iter().any(|page| {
                page.id == id && page.design.sites.is_empty() && page.objects.is_empty()
            })
    }

    pub(super) fn remove_page(
        &self,
        properties: &[u8],
        page_id: u32,
    ) -> Result<RemovedPage, String> {
        if !self.can_remove_page(page_id) {
            return Err("Only an empty UserForm Page can be removed, and a MultiPage must keep at least one Page".into());
        }
        let index = self
            .pages
            .iter()
            .position(|page| page.id == page_id)
            .ok_or_else(invalid)?;
        let site_index = self.page_site_index(page_id)?;
        let (strip_index, strip_site) = self.internal_tab_strip()?;
        let mapping = read_page_properties(properties, self.pages.len())?;
        if mapping.mask & 6 != 6
            || mapping.strip_id != strip_site.id
            || !mapping
                .ids
                .iter()
                .copied()
                .eq(self.pages.iter().map(|page| page.id))
        {
            return Err(invalid());
        }
        let (range, size_offset) = self
            .outer_design
            .stored_object_with_size(&self.outer_objects, strip_index)?;
        let (strip, selected) = tab_strip::remove_tab(&self.outer_objects[range.clone()], index)?;
        let (design, objects) = self.outer_design.replace_streamed_object(
            &self.outer_objects,
            range,
            size_offset,
            &strip,
        )?;
        let design = FormDesign::read(design)?.remove_site_record(site_index)?;
        let mut form = FormDesign::read(design)?;
        form.check_object_length(&objects)?;
        if self.tabs.selected == index as i32 {
            // If the selected Page was deleted, make its replacement visible in the Site
            // metadata as well as updating the selection in the internal TabStrip.
            let next = selected as usize;
            let original_index = next + usize::from(next >= index);
            let selected_id = self.pages[original_index].id;
            let old = self.page_site_index(selected_id)?;
            let shifted_site = old - usize::from(old > site_index);
            if self.tabs.items[original_index].visible && !form.sites[shifted_site].visible {
                form.write_site_flag(shifted_site, super::SiteFlag::Visible, true)?;
            }
        }
        Ok(RemovedPage {
            design: form.bytes,
            objects,
            properties: remove_page_properties(properties, mapping, index)?,
        })
    }

    fn page_site_index(&self, id: u32) -> Result<usize, String> {
        let mut sites = self
            .outer_design
            .sites
            .iter()
            .enumerate()
            .filter(|(_, site)| site.id == id);
        sites
            .next()
            .filter(|(_, site)| site.kind == 7 && !site.streamed && site.object_length == 0)
            .filter(|_| sites.next().is_none())
            .map(|(index, _)| index)
            .ok_or_else(invalid)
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
        let properties = read_page_properties(&extension, tabs.items.len())?;
        let max_nested_id = form
            .sites
            .iter()
            .map(|site| site.id)
            .chain(properties.ids.iter().copied())
            .max()
            .unwrap_or_default();
        let mut pages = Vec::with_capacity(properties.ids.len());
        for ((id, (effect, period)), tab) in properties
            .ids
            .into_iter()
            .zip(properties.transitions)
            .zip(&mut tabs.items)
        {
            tab.transition_effect = effect;
            tab.transition_period = period;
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
        visibility: &mut crate::vba_host::FormVisibility,
    ) -> Result<(), String> {
        let container = controls.len();
        controls.push(RuntimeControl {
            state: crate::vba_host::FormControlState::DesignTime,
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
            editing: super::TextEditing { font: self.font(), ..Default::default() },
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
                .append_controls(&layout.objects, Some(page), controls, visibility)?;
        }
        controls[container].tabs = Some(tabs);
        Ok(())
    }
}

fn page_ids(bytes: &[u8], count: usize) -> Result<Vec<u32>, String> {
    Ok(read_page_properties(bytes, count)?.ids)
}

struct PageProperties {
    ids: Vec<u32>,
    transitions: Vec<(u8, u16)>,
    records: Vec<Range<usize>>,
    ids_start: usize,
    metadata_start: usize,
    mask: u32,
    strip_id: u32,
}

fn read_page_properties(bytes: &[u8], count: usize) -> Result<PageProperties, String> {
    let mut stream = Reader::new(bytes);
    let mut records = Vec::with_capacity(count + 1);
    let mut transitions = Vec::with_capacity(count);
    for index in 0..=count {
        let start = stream.cursor;
        let mut record = stream.record(0x0200)?;
        let (mask, values) = record.fields(&[0, 4, 4])?;
        if mask & 1 != 0 || record.cursor != record.bytes.len() {
            return Err(invalid());
        }
        if index != 0 {
            if values[1] > 12 || values[2] > 10_000 {
                return Err(invalid());
            }
            transitions.push((values[1] as u8, values[2] as u16));
        }
        records.push(start..stream.cursor);
    }
    let metadata_start = stream.cursor;
    let mut properties = stream.record(0x0200)?;
    let (mask, values) = properties.fields(&[0, 4, 4, 4])?;
    if mask & 1 != 0 || properties.cursor != properties.bytes.len() || values[1] as usize != count {
        return Err(invalid());
    }
    let mut unique = BTreeSet::new();
    let mut ids = Vec::with_capacity(count);
    let ids_start = stream.cursor;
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
    Ok(PageProperties {
        ids,
        transitions,
        records,
        ids_start,
        metadata_start,
        mask,
        strip_id: values[2],
    })
}

fn swap_page_properties(
    bytes: &[u8],
    mut mapping: PageProperties,
    first: usize,
    second: usize,
) -> Result<Vec<u8>, String> {
    let mut edited = bytes.to_vec();
    super::swap_record_ranges(
        &mut edited,
        mapping.records[first + 1].clone(),
        mapping.records[second + 1].clone(),
    );
    let id_range = |index| mapping.ids_start + index * 4..mapping.ids_start + index * 4 + 4;
    super::swap_record_ranges(&mut edited, id_range(first), id_range(second));
    mapping.ids.swap(first, second);
    if page_ids(&edited, mapping.ids.len())? != mapping.ids {
        return Err(invalid());
    }
    Ok(edited)
}

fn set_page_transition(
    bytes: &[u8],
    mut mapping: PageProperties,
    index: usize,
    effect: u8,
    period: u16,
) -> Result<Vec<u8>, String> {
    if effect > 12 || period > 10_000 {
        return Err("The Page transition effect or duration is invalid".into());
    }
    if mapping.transitions[index] == (effect, period) {
        return Ok(bytes.to_vec());
    }
    let mask = (u32::from(effect != 0) << 1) | (u32::from(period != 0) << 2);
    let mut body = mask.to_le_bytes().to_vec();
    for value in [u32::from(effect), u32::from(period)] {
        if value != 0 {
            body.extend(value.to_le_bytes());
        }
    }
    let mut edited = bytes.to_vec();
    edited.splice(
        mapping.records[index + 1].clone(),
        persisted_record(0x0200, &body)?,
    );
    let verified = read_page_properties(&edited, mapping.ids.len())?;
    mapping.transitions[index] = (effect, period);
    if verified.ids != mapping.ids || verified.transitions != mapping.transitions {
        return Err(invalid());
    }
    Ok(edited)
}

fn remove_page_properties(
    bytes: &[u8],
    mut mapping: PageProperties,
    index: usize,
) -> Result<Vec<u8>, String> {
    let mut edited = bytes.to_vec();
    let id_start = mapping.ids_start + index * 4;
    edited.drain(id_start..id_start + 4);
    let count_offset = mapping.metadata_start + 8;
    mapping.ids.remove(index);
    edited[count_offset..count_offset + 4]
        .copy_from_slice(&(mapping.ids.len() as u32).to_le_bytes());
    edited.drain(mapping.records[index + 1].clone());
    if page_ids(&edited, mapping.ids.len())? != mapping.ids {
        return Err(invalid());
    }
    Ok(edited)
}

fn append_page_properties(
    bytes: &[u8],
    mapping: &PageProperties,
    strip_id: u32,
    page_id: u32,
) -> Result<Vec<u8>, String> {
    if mapping.mask & 6 != 6 || mapping.strip_id != strip_id || mapping.ids.contains(&page_id) {
        return Err(invalid());
    }
    let page_properties = persisted_record(0x0200, &[0; 4])?;
    let mut edited = bytes.to_vec();
    edited.splice(
        mapping.metadata_start..mapping.metadata_start,
        page_properties,
    );
    let count_offset = mapping.metadata_start + 8 + 8;
    let new_count = mapping.ids.len() + 1;
    edited[count_offset..count_offset + 4].copy_from_slice(&(new_count as u32).to_le_bytes());
    edited.extend(page_id.to_le_bytes());
    let mut expected = mapping.ids.clone();
    expected.push(page_id);
    if page_ids(&edited, new_count)? != expected {
        return Err(invalid());
    }
    Ok(edited)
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
    fn extends_page_metadata_and_preserves_transition_records_and_flags() {
        let mut bytes = persisted_record(0x0200, &[0; 4]).unwrap();
        bytes.extend(persisted_record(0x0200, &[6, 0, 0, 0, 3, 0, 0, 0, 10, 0, 0, 0]).unwrap());
        let metadata_start = bytes.len();
        bytes.extend(
            persisted_record(0x0200, &[14, 0, 0, 0, 1, 0, 0, 0, 5, 0, 0, 0, 1, 0, 0, 0]).unwrap(),
        );
        bytes.extend(7u32.to_le_bytes());
        let mappings = read_page_properties(&bytes, 1).unwrap();
        assert!(append_page_properties(&bytes, &mappings, 5, 7).is_err());
        assert!(append_page_properties(&bytes, &mappings, 6, 9).is_err());
        let edited = append_page_properties(&bytes, &mappings, 5, 9).unwrap();
        assert_eq!(&edited[..metadata_start], &bytes[..metadata_start]);
        assert_eq!(
            &edited[metadata_start + 20..metadata_start + 32],
            &bytes[metadata_start + 12..]
        );
        assert_eq!(page_ids(&edited, 2).unwrap(), [7, 9]);
        let mapping = read_page_properties(&edited, 2).unwrap();
        assert_eq!(remove_page_properties(&edited, mapping, 1).unwrap(), bytes);
        let mapping = read_page_properties(&edited, 2).unwrap();
        let transition = edited[mapping.records[1].clone()].to_vec();
        let reordered = swap_page_properties(&edited, mapping, 0, 1).unwrap();
        let mapping = read_page_properties(&reordered, 2).unwrap();
        assert_eq!(mapping.ids, [9, 7]);
        assert_eq!(reordered[mapping.records[2].clone()], transition);
        assert_eq!(
            swap_page_properties(&reordered, mapping, 0, 1).unwrap(),
            edited
        );
    }

    #[test]
    fn edits_only_the_requested_transition_record_and_restores_format_defaults() {
        let original = new_container(7).unwrap().properties;
        let get = |bytes| read_page_properties(bytes, 2).unwrap();
        let changed = set_page_transition(&original, get(&original), 1, 12, 10_000).unwrap();
        assert_eq!(get(&changed).transitions, [(0, 0), (12, 10_000)]);
        let original_range = get(&original).records[2].clone();
        let changed_range = get(&changed).records[2].clone();
        assert_eq!(
            &original[..original_range.start],
            &changed[..changed_range.start]
        );
        assert_eq!(
            &original[original_range.end..],
            &changed[changed_range.end..]
        );
        assert_eq!(
            set_page_transition(&changed, get(&changed), 1, 0, 0).unwrap(),
            original
        );
        assert!(set_page_transition(&original, get(&original), 1, 13, 0).is_err());
        assert!(set_page_transition(&original, get(&original), 1, 0, 10_001).is_err());
    }

    #[test]
    #[ignore = "requires IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE with native MultiPage1"]
    fn saves_a_page_transition_through_xlsm_without_touching_other_form_streams() {
        use super::super::super::{MAX_PROJECT_BYTES, inspect_project, read_stream, writer};
        use super::super::{ControlEdit, named_site};

        let fixture = std::env::var_os("IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(fixture).unwrap()).unwrap();
        let project = workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(project.clone()).unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = module.design.as_ref().unwrap().as_ref().unwrap();
        let (index, site) = named_site(&design.sites, "MultiPage1").unwrap();
        let layout = design.multi_page_layout(index).unwrap();
        let (page_id, page_name) = design.editable_pages(index)[1];
        let stream = Path::new("/UserForm1").join(format!("i{:02}/x", site.id));
        let edited = writer::edit_form_controls(
            project.clone(),
            "UserForm1",
            &ControlEdit::PageTransition {
                multi_page: "MultiPage1".into(),
                page_id,
                effect: 12,
                period: 750,
            },
        )
        .unwrap();
        let saved = workbook
            .source
            .save_with_workbook_vba_project(&workbook.presentation, edited, Default::default())
            .unwrap();
        let reopened = ibis_formats::open(saved).unwrap();
        let edited = reopened
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let mut before = cfb::CompoundFile::open(Cursor::new(project)).unwrap();
        let mut after = cfb::CompoundFile::open(Cursor::new(edited.clone())).unwrap();
        let paths: Vec<_> = before
            .walk()
            .filter(|entry| entry.is_stream())
            .map(|entry| entry.path().to_owned())
            .collect();
        assert_eq!(
            paths.len(),
            after.walk().filter(|entry| entry.is_stream()).count()
        );
        for path in paths {
            let previous = read_stream(&mut before, &path, MAX_PROJECT_BYTES).unwrap();
            let updated = read_stream(&mut after, &path, MAX_PROJECT_BYTES).unwrap();
            if path == stream {
                let previous_range = read_page_properties(&previous, layout.pages.len())
                    .unwrap()
                    .records[2]
                    .clone();
                let updated_range = read_page_properties(&updated, layout.pages.len())
                    .unwrap()
                    .records[2]
                    .clone();
                assert_eq!(
                    previous[..previous_range.start],
                    updated[..updated_range.start]
                );
                assert_eq!(previous[previous_range.end..], updated[updated_range.end..]);
                assert_ne!(previous[previous_range], updated[updated_range]);
            } else {
                assert_eq!(previous, updated, "{}", path.display());
            }
        }
        let updated = inspect_project(edited).unwrap();
        let module = updated
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = module.design.as_ref().unwrap().as_ref().unwrap();
        assert!(design.editable_pages(index).contains(&(page_id, page_name)));
        assert_eq!(design.page_transition(index, page_id), Some((12, 750)));
    }

    #[test]
    #[ignore = "requires IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE with native MultiPage1"]
    fn removes_only_the_storage_and_metadata_of_a_native_empty_page() {
        use super::super::super::{MAX_PROJECT_BYTES, inspect_project, read_stream, writer};
        use super::super::{ControlEdit, named_site};

        let fixture = std::env::var_os("IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(fixture).unwrap()).unwrap();
        let original = workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(original.clone()).unwrap();
        let form = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = form.design.as_ref().unwrap().as_ref().unwrap();
        let (index, site) = named_site(&design.sites, "MultiPage1").unwrap();
        let layout = design.multi_page_layout(index).unwrap();
        let removed = layout
            .pages
            .iter()
            .find(|page| layout.can_remove_page(page.id))
            .unwrap();
        let storage = Path::new("/UserForm1").join(format!("i{:02}", site.id));
        let page = storage.join(format!("i{:02}", removed.id));
        let edit = ControlEdit::RemovePage {
            multi_page: "MultiPage1".into(),
            page_id: removed.id,
        };

        let mut protected = cfb::CompoundFile::open(Cursor::new(original.clone())).unwrap();
        protected
            .create_stream(page.join("VendorExtension"))
            .unwrap()
            .write_all(&[1, 2, 3])
            .unwrap();
        protected.flush().unwrap();
        assert!(
            writer::edit_form_controls(protected.into_inner().into_inner(), "UserForm1", &edit)
                .unwrap_err()
                .contains("unrecognized storage")
        );

        let result = writer::edit_form_controls(original.clone(), "UserForm1", &edit).unwrap();
        let updated = inspect_project(result.clone()).unwrap();
        let source_views = |modules: &[super::super::super::Module]| {
            modules
                .iter()
                .map(|module| (module.name.clone(), module.source.clone()))
                .collect::<Vec<_>>()
        };
        assert_eq!(source_views(&modules), source_views(&updated));
        let form = updated
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = form.design.as_ref().unwrap().as_ref().unwrap();
        let remaining = design.multi_page_layout(index).unwrap();
        assert!(
            remaining.pages.iter().map(|page| page.id).eq(layout
                .pages
                .iter()
                .filter(|page| page.id != removed.id)
                .map(|page| page.id))
        );

        let mut before = cfb::CompoundFile::open(Cursor::new(original)).unwrap();
        let mut after = cfb::CompoundFile::open(Cursor::new(result)).unwrap();
        assert!(after.entry(&page).is_err());
        let paths: Vec<_> = before
            .walk()
            .filter(|entry| entry.is_stream() && entry.path().starts_with("/UserForm1"))
            .map(|entry| entry.path().to_owned())
            .collect();
        for path in paths {
            if !path.starts_with(&page)
                && !["f", "o", "x"]
                    .iter()
                    .any(|name| path == storage.join(name))
            {
                assert_eq!(
                    read_stream(&mut before, &path, MAX_PROJECT_BYTES).unwrap(),
                    read_stream(&mut after, &path, MAX_PROJECT_BYTES).unwrap(),
                    "{}",
                    path.display()
                );
            }
        }
    }

    #[test]
    #[ignore = "requires IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE with native MultiPage1"]
    fn saves_an_appended_page_in_a_native_multipage_and_can_place_controls_there() {
        use super::super::super::{MAX_PROJECT_BYTES, inspect_project, read_stream, writer};
        use super::super::{ControlEdit, NewControl, named_site};

        let path = std::env::var_os("IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE").unwrap();
        let book = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let original = book
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(original.clone()).unwrap();
        let form = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = form.design.as_ref().unwrap().as_ref().unwrap();
        let (index, multi_page) = named_site(&design.sites, "MultiPage1").unwrap();
        let initial = design.multi_page_layout(index).unwrap();
        let page_views = |layout: &Design| {
            layout
                .pages()
                .map(|(page, name)| (page.id, name.to_owned()))
                .collect::<Vec<_>>()
        };
        let original_pages = page_views(initial);
        let mut before = cfb::CompoundFile::open(Cursor::new(original.clone())).unwrap();
        let edited = writer::edit_form_controls(
            original,
            "UserForm1",
            &ControlEdit::AppendPage {
                multi_page: "MultiPage1".into(),
            },
        )
        .unwrap();
        let root = Path::new("/UserForm1");
        let storage = root.join(format!("i{:02}", multi_page.id));
        let mut after = cfb::CompoundFile::open(Cursor::new(edited.clone())).unwrap();
        let paths: Vec<_> = before
            .walk()
            .filter(|entry| entry.is_stream())
            .map(|entry| entry.path().to_owned())
            .collect();
        assert_eq!(
            after.walk().filter(|entry| entry.is_stream()).count(),
            paths.len() + 3
        );
        for path in paths {
            if path != root.join("f")
                && !["f", "o", "x"]
                    .iter()
                    .any(|name| path == storage.join(name))
            {
                assert_eq!(
                    read_stream(&mut before, &path, MAX_PROJECT_BYTES).unwrap(),
                    read_stream(&mut after, &path, MAX_PROJECT_BYTES).unwrap(),
                    "{}",
                    path.display(),
                );
            }
        }
        let modules = inspect_project(edited.clone()).unwrap();
        let form = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = form.design.as_ref().unwrap().as_ref().unwrap();
        let result = design.multi_page_layout(index).unwrap();
        let updated_pages = page_views(result);
        assert_eq!(&updated_pages[..original_pages.len()], &original_pages);
        let (added_id, added_name) = updated_pages.last().unwrap();
        assert_eq!(added_name, "Page5");
        assert!(
            original_pages
                .iter()
                .all(|(_, name)| !name.eq_ignore_ascii_case(added_name))
        );
        assert_eq!(result.page_tab(*added_id).unwrap().caption, "Page5");
        assert_eq!(result.tabs.selected, initial.tabs.selected);
        let original_records = &initial.outer_design;
        let changed_records = &result.outer_design;
        for (before, after) in original_records.sites.iter().zip(&changed_records.sites) {
            if before.kind != 18 {
                assert_eq!(
                    original_records.bytes[before.record.clone()],
                    changed_records.bytes[after.record.clone()]
                );
            }
        }

        let with_control = writer::edit_form_controls(
            edited,
            "UserForm1",
            &ControlEdit::AppendInPage {
                multi_page: "MultiPage1".into(),
                page_id: *added_id,
                control: NewControl::Label,
            },
        )
        .unwrap();
        let modules = inspect_project(with_control.clone()).unwrap();
        let form = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = form.design.as_ref().unwrap().as_ref().unwrap();
        let (page, _) = design.nested_layout(index, Some(*added_id)).unwrap();
        assert_eq!(page.sites.len(), 1);
        assert_eq!(page.sites[0].kind, 21);
        assert!(page.sites[0].id > *added_id);
        let (label_id, label_name) = (page.sites[0].id, page.sites[0].name.clone());

        let reordered = writer::edit_form_controls(
            with_control.clone(),
            "UserForm1",
            &ControlEdit::MovePage {
                multi_page: "MultiPage1".into(),
                page_id: *added_id,
                direction: TabOrderDirection::Earlier,
            },
        )
        .unwrap();
        let modules = inspect_project(reordered.clone()).unwrap();
        let form = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = form.design.as_ref().unwrap().as_ref().unwrap();
        let moved = design.multi_page_layout(index).unwrap();
        assert_eq!(moved.pages[moved.pages.len() - 2].id, *added_id);
        assert_eq!(moved.page_tab(*added_id).unwrap().caption, "Page5");
        let (page, _) = design.nested_layout(index, Some(*added_id)).unwrap();
        assert_eq!(page.sites[0].id, label_id);
        assert_eq!(page.sites[0].name, label_name);

        for page_id in [moved.pages[0].id, u32::MAX] {
            assert!(
                writer::edit_form_controls(
                    reordered.clone(),
                    "UserForm1",
                    &ControlEdit::MovePage {
                        multi_page: "MultiPage1".into(),
                        page_id,
                        direction: TabOrderDirection::Earlier,
                    },
                )
                .is_err()
            );
        }
        {
            let selected = usize::try_from(moved.tabs.selected).unwrap();
            let selected_id = moved.pages[selected].id;
            let direction = if selected == 0 {
                TabOrderDirection::Later
            } else {
                TabOrderDirection::Earlier
            };
            let selected_move = writer::edit_form_controls(
                reordered.clone(),
                "UserForm1",
                &ControlEdit::MovePage {
                    multi_page: "MultiPage1".into(),
                    page_id: selected_id,
                    direction,
                },
            )
            .unwrap();
            let modules = inspect_project(selected_move).unwrap();
            let form = modules
                .iter()
                .find(|module| module.name == "UserForm1")
                .unwrap();
            let design = form.design.as_ref().unwrap().as_ref().unwrap();
            let moved = design.multi_page_layout(index).unwrap();
            assert_eq!(moved.pages[moved.tabs.selected as usize].id, selected_id);
            assert_ne!(moved.tabs.selected as usize, selected);
        }
        let mut before = cfb::CompoundFile::open(Cursor::new(with_control)).unwrap();
        let mut after = cfb::CompoundFile::open(Cursor::new(reordered)).unwrap();
        let paths: Vec<_> = before
            .walk()
            .filter(|entry| entry.is_stream())
            .map(|entry| entry.path().to_owned())
            .collect();
        assert_eq!(
            paths.len(),
            after.walk().filter(|entry| entry.is_stream()).count()
        );
        for path in paths {
            if path != storage.join("o") && path != storage.join("x") {
                assert_eq!(
                    read_stream(&mut before, &path, MAX_PROJECT_BYTES).unwrap(),
                    read_stream(&mut after, &path, MAX_PROJECT_BYTES).unwrap(),
                    "{}",
                    path.display()
                );
            }
        }
    }

    #[test]
    fn resolves_multipage_child_storages_in_x_stream_order() {
        let mut file = cfb::CompoundFile::create(Cursor::new(Vec::new())).unwrap();
        let mut extension = persisted_record(0x0200, &[0; 4]).unwrap();
        let mut first_page = Vec::new();
        for field in [6u32, 3, 10] {
            first_page.extend(field.to_le_bytes());
        }
        extension.extend(persisted_record(0x0200, &first_page).unwrap());
        extension.extend(persisted_record(0x0200, &[0; 4]).unwrap());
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
Sub Transitions()
    Dim mp As MSForms.MultiPage, page As MSForms.Page, extra As MSForms.Page
    Dim effect As MSForms.fmTransitionEffect
    Set mp = Me.Book
    Set page = mp.Pages(0)
    Debug.Print page.TransitionEffect, page.TransitionPeriod, VarType(page.TransitionPeriod)
    Debug.Print mp.Pages(1).TransitionEffect, mp.Pages(1).TransitionPeriod
    effect = MSForms.fmTransitionEffectPushLeft
    page.TransitionEffect = effect
    page.TransitionPeriod = "10000"
    page.Index = 1
    Debug.Print mp.Pages(1) Is page, page.TransitionEffect, page.TransitionPeriod
    On Error Resume Next
    page.TransitionEffect = 13
    Debug.Print Err.Number, page.TransitionEffect
    Err.Clear
    page.TransitionPeriod = -1
    Debug.Print Err.Number, page.TransitionPeriod
    Err.Clear
    page.TransitionPeriod = "zero"
    Debug.Print Err.Number
    Err.Clear
    page.TransitionPeriod = Null
    Debug.Print Err.Number
    Err.Clear
    page.TransitionPeriod = 1E20
    Debug.Print Err.Number
    On Error GoTo 0
    page.TransitionPeriod = CCur(2.5)
    Debug.Print page.TransitionPeriod
    page.TransitionPeriod = CDec("2.50000000000000000001")
    Debug.Print page.TransitionPeriod
    page.Index = 0
    Set extra = mp.Pages.Add()
    Debug.Print extra.TransitionEffect, extra.TransitionPeriod
    mp.Pages.Remove extra.Index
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
        let transitions = runner
            .invoke_form(
                &mut workbook,
                worksheet,
                "Transitions",
                &mut runtime,
                &mut true,
            )
            .unwrap();
        assert_eq!(
            transitions.immediate_output,
            [
                "3\t10\t3",
                "0\t0",
                "True\t12\t10000",
                "380\t12",
                "380\t10000",
                "13",
                "94",
                "6",
                "2",
                "2",
                "0\t0",
            ]
        );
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
