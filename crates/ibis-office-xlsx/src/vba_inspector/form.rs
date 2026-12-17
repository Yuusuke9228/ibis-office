// SPDX-License-Identifier: AGPL-3.0-only

//! Byte-preserving design edits for the MS-OFORMS Form stream.

use crate::vba_host::{
    CommandKeys, ControlKind, ControlSource, FormTab, ListBox, MatchEntry, NumericControl, RuntimeControl,
    RuntimeForm, TextEditing, form_binding, validate_control_name,
};
use std::{
    collections::{BTreeMap, BTreeSet},
    io::{Read, Seek},
    ops::Range,
    path::{Path, PathBuf},
};

mod image_control;
pub(super) mod multi_page;
mod tab_strip;
mod text_options;
pub(super) use tab_strip::{TabFlag, TabTextProperty};
pub(super) use text_options::{LineOptions, TextOptions};

const FORM_FIELDS: &[usize; 28] = &[
    0, 4, 4, 4, 0, 0, 4, 1, 1, 1, 0, 0, 0, 4, 0, 2, 1, 1, 4, 4, 2, 2, 4, 1, 0, 1, 4, 4,
];
const SITE_FIELDS: &[usize; 15] = &[4, 4, 4, 4, 4, 4, 2, 2, 0, 2, 0, 4, 4, 4, 4];
const CLASS_INFO_FIELDS: [usize; 15] = [0, 0, 0, 0, 4, 4, 4, 2, 2, 2, 2, 2, 2, 4, 2];
// RefEdit.Ctrl, encoded as an [MS-DTYP] GUID.
const REFEDIT_CLSID: [u8; 16] = [
    0x12, 0x45, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00, 0xc0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46,
];
const SITE_FLAGS_PRESENT: u32 = 1 << 4;
const DEFAULT_SITE_FLAGS: u32 = 0x33;
const STD_FONT: [u8; 16] = [
    0x03, 0x52, 0xe3, 0x0b, 0x91, 0x8f, 0xce, 0x11, 0x9d, 0xe3, 0x00, 0xaa, 0x00, 0x4b, 0xb8, 0x51,
];
pub(super) const TEXT_PROPS: [u8; 16] = [
    0x20, 0x09, 0xc2, 0xaf, 0x4e, 0xda, 0xce, 0x11, 0xb9, 0x43, 0x00, 0xaa, 0x00, 0x68, 0x87, 0xb4,
];
const STD_PICTURE: [u8; 16] = [
    0x04, 0x52, 0xe3, 0x0b, 0x91, 0x8f, 0xce, 0x11, 0x9d, 0xe3, 0x00, 0xaa, 0x00, 0x4b, 0xb8, 0x51,
];

fn invalid() -> String {
    "Invalid or unsupported UserForm design record".into()
}

struct Reader<'a> {
    bytes: &'a [u8],
    cursor: usize,
}

impl<'a> Reader<'a> {
    fn new(bytes: &'a [u8]) -> Self {
        Self { bytes, cursor: 0 }
    }

    fn take(&mut self, count: usize) -> Result<&'a [u8], String> {
        let end = self.cursor.checked_add(count).ok_or_else(invalid)?;
        let bytes = self.bytes.get(self.cursor..end).ok_or_else(invalid)?;
        self.cursor = end;
        Ok(bytes)
    }

    fn align(&mut self, alignment: usize) -> Result<(), String> {
        self.take(self.cursor.next_multiple_of(alignment) - self.cursor)?;
        Ok(())
    }

    fn word(&mut self, width: usize) -> Result<u32, String> {
        self.align(width)?;
        self.packed_word(width)
    }

    fn packed_word(&mut self, width: usize) -> Result<u32, String> {
        let mut value = [0; 4];
        value[..width].copy_from_slice(self.take(width)?);
        Ok(u32::from_le_bytes(value))
    }

    fn record(&mut self, version: u32) -> Result<Self, String> {
        if self.packed_word(2)? != version {
            return Err(invalid());
        }
        let size = self.packed_word(2)? as usize;
        Ok(Self::new(self.take(size)?))
    }

    fn form_font(&mut self) -> Result<Option<crate::vba_host::form_fonts::FormFont>, String> {
        use crate::vba_host::form_fonts::FormFont;

        Ok(match self.take(16)? {
            guid if guid == STD_FONT => {
                if self.packed_word(1)? != 1 {
                    return Err(invalid());
                }
                let charset = self.packed_word(2)? as i16;
                let effects = self.packed_word(1)?;
                let weight = self.packed_word(2)? as i16;
                let size = i64::from(self.packed_word(4)?);
                let length = self.packed_word(1)? as usize;
                let family = self.take(length)?;
                if (1..32).contains(&length) && family.is_ascii() && !family.contains(&0)
                    && (0..=1000).contains(&weight) && (1..=655_350_000).contains(&size)
                {
                    Some(FormFont {
                        family: family.iter().copied().map(char::from).collect(),
                        charset,
                        weight,
                        size,
                        italic: effects & 2 != 0,
                        underline: effects & 4 != 0,
                        strikethrough: effects & 8 != 0,
                    })
                } else {
                    None
                }
            }
            guid if guid == TEXT_PROPS => {
                text_props_font(self.record(0x0200)?).ok()
            }
            _ => return Err("Unknown UserForm font format".into()),
        })
    }

    fn skip_picture(&mut self) -> Result<(), String> {
        self.picture().map(|_| ())
    }

    fn picture(&mut self) -> Result<&'a [u8], String> {
        if self.take(16)? != STD_PICTURE || self.packed_word(4)? != 0x746c {
            return Err(invalid());
        }
        let length = self.packed_word(4)? as usize;
        self.take(length)
    }

    fn fields<const N: usize>(&mut self, sizes: &[usize; N]) -> Result<(u32, [u32; N]), String> {
        let mask = self.word(4)?;
        if mask >> N != 0 {
            return Err(invalid());
        }
        let data = self.fields_for_mask(u64::from(mask), sizes)?;
        Ok((mask, data))
    }

    fn fields_for_mask<const N: usize>(
        &mut self,
        mask: u64,
        sizes: &[usize; N],
    ) -> Result<[u32; N], String> {
        let mut data = [0; N];
        for (index, &width) in sizes.iter().enumerate() {
            if width > 0 && mask & (1 << index) != 0 {
                data[index] = self.word(width)?;
            }
        }
        self.align(4)?;
        Ok(data)
    }

    fn string_bytes(&mut self, length: u32) -> Result<&'a [u8], String> {
        let count = (length & 0x7fff_ffff) as usize;
        if count > 65536 {
            return Err(invalid());
        }
        let bytes = self.take(count)?;
        self.align(4)?;
        Ok(bytes)
    }

    fn string(&mut self, length: u32) -> Result<String, String> {
        let bytes = self.string_bytes(length)?;
        if length & 0x8000_0000 != 0 {
            Ok(bytes.iter().copied().map(char::from).collect())
        } else {
            let (pairs, remainder) = bytes.as_chunks::<2>();
            if !remainder.is_empty() {
                return Err(invalid());
            }
            let utf16: Vec<u16> = pairs.iter().copied().map(u16::from_le_bytes).collect();
            String::from_utf16(&utf16).map_err(|_| invalid())
        }
    }
}

#[derive(Clone)]
pub(super) struct Site {
    pub name: String,
    pub depth: u8,
    pub kind: u16,
    refedit: bool,
    id: u32,
    object_length: usize,
    record: Range<usize>,
    streamed: bool,
    tag: String,
    tooltip: String,
    control_source: String,
    row_source: String,
    visible: bool,
    tab_index: i16,
    tab_index_offset: Option<usize>,
    tab_stop: bool,
    command_keys: CommandKeys,
    position: Option<usize>,
}

#[derive(Clone)]
pub(super) struct FormDesign {
    pub bytes: Vec<u8>,
    pub sites: Vec<Site>,
    pub changed: bool,
    width: f64,
    height: f64,
    displayed_size_offset: Option<usize>,
    cycle_within: bool,
    viewport: crate::vba_host::form_viewport::FormViewport,
    caption: Option<String>,
    font: Option<crate::vba_host::form_fonts::FormFont>,
    font_stream: Range<usize>,
    frame_caption: Option<String>,
    frame_tag: Option<String>,
    pub(super) modeless_by_default: bool,
    caption_layout: Option<CaptionLayout>,
    site_data: Range<usize>,
    depths_end: usize,
    site_records: Range<usize>,
    frames: BTreeMap<u32, Result<(FormDesign, Vec<u8>), String>>,
    multipages: BTreeMap<u32, Result<multi_page::Design, String>>,
}

#[derive(Clone, Copy)]
pub(super) enum NewControl {
    CommandButton,
    Label,
    TextBox,
    Frame,
    MultiPage,
    Image,
    TabStrip,
    SpinButton,
    ScrollBar,
    ComboBox,
    ListBox,
    CheckBox,
    OptionButton,
    ToggleButton,
}

#[derive(Clone, Copy)]
pub(super) enum TabOrderDirection {
    Earlier,
    Later,
}

#[derive(Clone, Copy)]
pub(super) enum SiteFlag {
    TabStop,
    Visible,
    DefaultButton,
    CancelButton,
}

impl SiteFlag {
    fn mask(self) -> u32 {
        match self {
            Self::TabStop => 1,
            Self::Visible => 1 << 1,
            Self::DefaultButton => 1 << 2,
            Self::CancelButton => 1 << 3,
        }
    }
}

#[derive(Clone)]
pub(super) enum CycleTarget {
    UserForm,
    Frame(String),
    Page { multi_page: String, page_id: u32 },
}

pub(super) enum ControlEdit {
    Cycle { target: CycleTarget, within: bool },
    Append(NewControl),
    AppendInFrame {
        frame: String,
        control: NewControl,
    },
    AppendInPage {
        multi_page: String,
        page_id: u32,
        control: NewControl,
    },
    NestedGeometry {
        container: String,
        page_id: Option<u32>,
        child: String,
        position: (f64, f64),
        size: Option<(f64, f64)>,
    },
    RemoveNested {
        container: String,
        page_id: Option<u32>,
        child: String,
    },
    NestedText {
        container: String,
        page_id: Option<u32>,
        child: String,
        text: String,
    },
    PicturePosition { target: ControlTarget, position: u8 },
    Picture {
        target: ControlTarget,
        bytes: Option<Vec<u8>>,
    },
    CaptionWrap { target: ControlTarget, enabled: bool },
    ColumnHeads { target: ControlTarget, enabled: bool },
    Accelerator { target: ControlTarget, key: u16 },
    TextAlignment { target: ControlTarget, alignment: crate::vba_host::FormTextAlign },
    Font {
        target: ControlTarget,
        family: String,
        height_twips: u32,
    },
    FormFont { family: String, height_twips: u32 },
    TextOptions {
        target: ControlTarget,
        options: TextOptions,
    },
    TabProperty {
        target: TabTarget,
        edit: TabPropertyEdit,
    },
    AppendPage {
        multi_page: String,
    },
    MovePage {
        multi_page: String,
        page_id: u32,
        direction: TabOrderDirection,
    },
    RemovePage {
        multi_page: String,
        page_id: u32,
    },
    PageTransition {
        multi_page: String,
        page_id: u32,
        effect: u8,
        period: u16,
    },
    SiteText {
        target: ControlTarget,
        tag: String,
        tooltip: String,
    },
    SiteSource {
        target: ControlTarget,
        binding: SiteBinding,
        source: String,
    },
    RenameControl {
        target: ControlTarget,
        name: String,
    },
    SiteFlags {
        target: ControlTarget,
        visible: Option<bool>,
        tab_stop: Option<bool>,
    },
    CommandFocus {
        target: ControlTarget,
        enabled: bool,
    },
    CommandRole {
        target: ControlTarget,
        flag: SiteFlag,
        enabled: bool,
    },
    SiteTabOrder {
        target: ControlTarget,
        direction: TabOrderDirection,
    },
    Remove(String),
    Text {
        site: String,
        text: String,
    },
    Resize {
        site: String,
        width: f64,
        height: f64,
    },
}

#[derive(Clone)]
pub(super) enum TabTarget {
    TabStrip { site: String, tab: usize },
    Page { multi_page: String, page_id: u32 },
}

#[derive(Clone)]
pub(super) enum TabPropertyEdit {
    Text(TabTextProperty, String),
    Flag(TabFlag, bool),
}

impl TabPropertyEdit {
    fn apply(&self, object: &[u8], index: usize) -> Result<Vec<u8>, String> {
        match self {
            Self::Text(property, value) => tab_strip::set_text(object, index, *property, value),
            Self::Flag(flag, value) => tab_strip::set_flag(object, index, *flag, *value),
        }
    }
}

#[derive(Clone)]
pub(super) enum ControlTarget {
    Root(String),
    Nested {
        container: String,
        page_id: Option<u32>,
        child: String,
    },
}

pub(super) struct ControlObjectChange {
    pub storage_ids: Vec<u32>,
    pub design: Vec<u8>,
    pub objects: Vec<u8>,
}

pub(super) struct SiteDesignChange {
    pub container_id: Option<u32>,
    pub page_id: Option<u32>,
    pub design: Vec<u8>,
}

#[derive(Default)]
struct SiteNamespace {
    names: BTreeSet<String>,
    max_id: u32,
}

pub(super) struct NestedAppend {
    pub id: u32,
    pub parent_design: Vec<u8>,
    pub design: Vec<u8>,
    pub objects: Vec<u8>,
    pub page: Option<PageDestination>,
    pub container: Option<AppendedContainer>,
}

pub(super) struct AppendedContainer {
    pub kind: NewControl,
    pub id: u32,
    pub name: String,
}

pub(super) struct PageDestination {
    pub id: u32,
    pub multi_page_design: Vec<u8>,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum SiteBinding {
    ControlSource,
    RowSource,
}

impl SiteBinding {
    pub(super) fn validate(
        self,
        workbook: &ibis_doc_model::Presentation,
        worksheet: ibis_doc_model::SlideId,
        source: &str,
    ) -> Result<(), String> {
        if source.is_empty() {
            return Ok(());
        }
        match self {
            Self::ControlSource => {
                form_binding::resolve_cell(workbook, worksheet, source).map(|_| ())
            }
            Self::RowSource => {
                form_binding::populate_rows(workbook, worksheet, source, &mut ListBox::default())
                    .map(|_| ())
                    .map_err(|error| error.message)
            }
        }
    }
}

pub(super) struct ChildGeometry<'a> {
    pub name: &'a str,
    pub position: Option<(f64, f64)>,
    pub size: Option<(f64, f64)>,
    pub removable: bool,
    pub text: Option<String>,
    pub text_box: bool,
    pub picture: Option<bool>,
    pub picture_position: Option<u8>,
    pub site_text: Option<(&'a str, &'a str)>,
    pub source: Option<(SiteBinding, &'a str)>,
    pub visible: Option<bool>,
    pub tab_stop: Option<bool>,
    pub tab_order: Option<(i16, bool, bool)>,
    pub text_options: Option<TextOptions>,
    pub command_keys: Option<CommandKeys>,
    pub caption_wrap: Option<bool>,
    pub column_heads: Option<bool>,
    pub accelerator: Option<u16>,
    pub text_alignment: Option<crate::vba_host::FormTextAlign>,
    pub font: Option<crate::vba_host::form_fonts::FormFont>,
}

pub(super) struct ChildStreamsChange {
    pub parent_id: u32,
    pub design: Option<Vec<u8>>,
    pub objects: Option<Vec<u8>>,
}

impl NewControl {
    pub(super) fn is_container(self) -> bool {
        matches!(self, Self::Frame | Self::MultiPage)
    }

    fn reserved_site_ids(self) -> u32 {
        // MultiPage, its internal TabStrip, and its two initial Page sites.
        if matches!(self, Self::MultiPage) {
            4
        } else {
            1
        }
    }

    fn site_properties(self) -> (&'static str, u16, u32) {
        let streamed_visible = (1 << 4) | (1 << 1);
        match self {
            Self::CommandButton => ("CommandButton", 17, streamed_visible | 1),
            Self::Label => ("Label", 21, streamed_visible),
            Self::TextBox => ("TextBox", 23, streamed_visible | 1),
            Self::Frame => ("Frame", 14, (1 << 18) | (1 << 5) | (1 << 1) | 1),
            Self::MultiPage => ("MultiPage", 57, (1 << 18) | (1 << 5) | (1 << 1) | 1),
            Self::Image => ("Image", 12, streamed_visible),
            Self::TabStrip => ("TabStrip", 18, streamed_visible | 1),
            Self::SpinButton => ("SpinButton", 16, streamed_visible | 1),
            Self::ScrollBar => ("ScrollBar", 47, streamed_visible | 1),
            Self::ComboBox => ("ComboBox", 25, streamed_visible | 1),
            Self::ListBox => ("ListBox", 24, streamed_visible | 1),
            Self::CheckBox => ("CheckBox", 26, streamed_visible | 1),
            Self::OptionButton => ("OptionButton", 27, streamed_visible | 1),
            Self::ToggleButton => ("ToggleButton", 28, streamed_visible | 1),
        }
    }
}

#[derive(Clone)]
struct CaptionLayout {
    length_offset: usize,
    bytes: Range<usize>,
}

impl FormDesign {
    pub fn read(bytes: Vec<u8>) -> Result<Self, String> {
        let mut stream = Reader::new(&bytes);
        let mut form = stream.record(0x0400)?;
        let (mask, data) = form.fields(FORM_FIELDS)?;
        let (width, height, displayed_size_offset) = if mask & (1 << 10) != 0 {
            let offset = 4 + form.cursor;
            (
                to_points(form.word(4)?),
                to_points(form.word(4)?),
                Some(offset),
            )
        } else {
            (240., 180., None)
        };
        let extent = if mask & (1 << 11) != 0 {
            [to_points(form.word(4)?), to_points(form.word(4)?)]
        } else {
            [to_points(4000), to_points(3000)]
        };
        let position = if mask & (1 << 12) != 0 {
            [to_points(form.word(4)?), to_points(form.word(4)?)]
        } else {
            [0.; 2]
        };
        let flags = if mask & (1 << 9) != 0 { data[9] as u8 } else { 12 };
        let viewport = crate::vba_host::form_viewport::FormViewport {
            extent,
            position,
            bars: flags & 3,
            keep_visible: (flags >> 2) & 3,
        };
        let (caption, caption_layout) = if mask & (1 << 19) != 0 {
            let mut fields = Reader::new(form.bytes);
            fields.word(4)?;
            for (bit, &width) in FORM_FIELDS[..19].iter().enumerate() {
                if width != 0 && mask & (1 << bit) != 0 {
                    fields.word(width)?;
                }
            }
            let start = form.cursor + 4;
            let caption = form.string(data[19])?;
            let layout = CaptionLayout {
                length_offset: 4 + fields.cursor.next_multiple_of(4),
                bytes: start..form.cursor + 4,
            };
            (Some(caption), Some(layout))
        } else {
            (None, None)
        };
        if mask & (1 << 15) != 0 {
            stream.skip_picture()?;
        }
        let font_start = stream.cursor;
        let font = if mask & (1 << 20) != 0 { stream.form_font()? } else { None };
        let font_stream = font_start..stream.cursor;
        if mask & (1 << 21) != 0 {
            stream.skip_picture()?;
        }
        let mut class_table = Vec::new();
        if data[6] & (1 << 15) == 0 {
            let classes = stream.packed_word(2)?;
            for _ in 0..classes {
                class_table.push(read_site_class_id(stream.record(0)?));
            }
        }
        let count =
            u32::from_le_bytes(*stream.take(4)?.first_chunk().ok_or_else(invalid)?) as usize;
        let size = u32::from_le_bytes(*stream.take(4)?.first_chunk().ok_or_else(invalid)?) as usize;
        if count > 1024 {
            return Err(invalid());
        }
        let start = stream.cursor;
        let mut records = Reader::new(stream.take(size)?);
        let mut depths = Vec::with_capacity(count);
        while depths.len() < count {
            let (depth, quantity) = site_depth_run(&mut records)?;
            if depths.len() + quantity > count {
                return Err(invalid());
            }
            depths.resize(depths.len() + quantity, depth);
        }
        let depths_end = start + records.cursor;
        records.align(4)?;
        let site_start = start + records.cursor;
        let mut sites = Vec::with_capacity(count);
        for depth in depths {
            records.align(2)?;
            let record_start = start + records.cursor;
            let body = record_start + 4;
            let mut site = records.record(0)?;
            let (mask, values) = site.fields(SITE_FIELDS)?;
            let name = site.string(values[0])?;
            let tag = site.string(values[1])?;
            let position = if mask & (1 << 8) != 0 {
                site.align(4)?;
                let offset = body + site.cursor;
                site.take(8)?;
                Some(offset)
            } else {
                None
            };
            let tooltip = site.string(values[11])?;
            site.string_bytes(values[12])?; // RuntimeLicKey is kept in the original record.
            let control_source = site.string(values[13])?;
            let row_source = site.string(values[14])?;
            let kind = if mask & (1 << 7) != 0 {
                values[7] as u16
            } else {
                0x7fff
            };
            let flags = if mask & SITE_FLAGS_PRESENT == 0 {
                DEFAULT_SITE_FLAGS
            } else {
                values[4]
            };
            sites.push(Site {
                name,
                depth,
                kind,
                refedit: kind
                    .checked_sub(0x8000)
                    .and_then(|index| class_table.get(usize::from(index)))
                    .is_some_and(|class| *class == Some(REFEDIT_CLSID)),
                id: values[2],
                object_length: values[5] as usize,
                record: record_start..start + records.cursor,
                streamed: flags & (1 << 4) != 0,
                tag,
                tooltip,
                control_source,
                row_source,
                visible: flags & SiteFlag::Visible.mask() != 0,
                tab_index: if mask & (1 << 6) != 0 {
                    values[6] as i16
                } else {
                    -1
                },
                tab_index_offset: (mask & (1 << 6) != 0)
                    .then(|| body + 4 + 4 * (mask & 0x3f).count_ones() as usize),
                tab_stop: flags & SiteFlag::TabStop.mask() != 0,
                // MS-OFORMS SITE_FLAG, bits 2 and 3.
                command_keys: CommandKeys {
                    default: flags & SiteFlag::DefaultButton.mask() != 0,
                    cancel: flags & SiteFlag::CancelButton.mask() != 0,
                    ..Default::default()
                },
                position,
            });
        }
        let site_records = site_start..start + records.cursor;
        Ok(Self {
            bytes,
            sites,
            changed: false,
            width,
            height,
            displayed_size_offset,
            cycle_within: data[16] == 2,
            viewport,
            caption,
            font,
            font_stream,
            frame_caption: None,
            frame_tag: None,
            modeless_by_default: false,
            caption_layout,
            site_data: start - 8..start + size,
            depths_end,
            site_records,
            frames: BTreeMap::new(),
            multipages: BTreeMap::new(),
        })
    }

    pub fn empty_template(mut self, name: &str) -> Result<Vec<u8>, String> {
        self.rename_caption(name)?;
        self.bytes.splice(self.site_data, [0; 8]);
        Ok(self.bytes)
    }

    pub fn instantiate(&self, name: &str, objects: &[u8]) -> Result<RuntimeForm, String> {
        let mut controls = Vec::new();
        let mut visibility = crate::vba_host::FormVisibility::default();
        // MS-OFORMS FormPropMask. The picture follows both MouseIcon and Font.
        let mut stream = Reader::new(&self.bytes);
        let (mask, fields) = stream.record(0x0400)?.fields(FORM_FIELDS)?;
        let background = &mut visibility.background;
        if mask & (1 << 23) != 0 {
            background.alignment = fields[23] as u8;
        }
        background.tiled = mask & (1 << 24) != 0;
        background.size_mode = fields[25] as u8;
        if mask & (1 << 21) != 0 {
            stream.cursor = self.font_stream.end;
            background.decode_data(stream.picture()?, 16 * 1024 * 1024, (96, 96))?;
        }
        self.append_controls(objects, None, &mut controls, &mut visibility)?;
        visibility.modeless_by_default = self.modeless_by_default;
        Ok(RuntimeForm {
            font: self.font.clone(),
            tag: self.frame_tag.clone().unwrap_or_default(),
            name: name.into(),
            caption: self.caption().unwrap_or(name).into(),
            width: self.width,
            height: self.height,
            controls,
            close_requested: false,
            visibility,
            abrupt_end: false,
            return_integer: None,
            focus: Default::default(),
        })
    }

    pub(super) fn instantiate_for_workbook(
        &self,
        name: &str,
        objects: &[u8],
        workbook: &ibis_doc_model::Presentation,
        worksheet: ibis_doc_model::SlideId,
    ) -> Result<RuntimeForm, String> {
        let mut model = self.instantiate(name, objects)?;
        model.bind_workbook(workbook, worksheet)?;
        Ok(model)
    }

    pub(super) fn load_frames<R: Read + Seek>(
        &mut self,
        file: &mut cfb::CompoundFile<R>,
        storage: &Path,
        depth: usize,
    ) {
        for site in self.sites.iter().filter(|site| site.kind == 57) {
            self.multipages.entry(site.id).or_insert_with(|| {
                let child = storage.join(format!("i{:02}", site.id));
                multi_page::Design::load(file, &child, depth + 1)
            });
        }
        for site in self.sites.iter().filter(|site| site.kind == 14) {
            self.frames.entry(site.id).or_insert_with(|| {
                if depth >= 16 {
                    return Err("UserForm nesting limit exceeded".into());
                }
                let child = storage.join(format!("i{:02}", site.id));
                let mut design = Self::read(super::read_stream(
                    file,
                    child.join("f"),
                    super::MAX_DIRECTORY_BYTES,
                )?)?;
                let objects =
                    super::read_stream(file, child.join("o"), super::MAX_DIRECTORY_BYTES)?;
                design.load_frames(file, &child, depth + 1);
                Ok((design, objects))
            });
        }
    }

    fn append_controls(
        &self,
        objects: &[u8],
        parent: Option<usize>,
        controls: &mut Vec<RuntimeControl>,
        visibility: &mut crate::vba_host::FormVisibility,
    ) -> Result<(), String> {
        if self.cycle_within {
            visibility.tab_cycles.insert(parent);
        }
        visibility.viewports.insert(parent, self.viewport);
        let mut stream = Reader::new(objects);
        for (index, site) in self.sites.iter().enumerate() {
            if controls.len() >= 1024 {
                return Err("UserForm control limit exceeded".into());
            }
            if site.depth != 0 {
                return Err("Unsupported UserForm site depth within a storage".into());
            }
            let (left, top) = self.position(index).unwrap_or_default();
            if site.kind == 57 {
                let design = self
                    .multipages
                    .get(&site.id)
                    .ok_or("UserForm MultiPage storage is unavailable")?
                    .as_ref()
                    .map_err(String::clone)?;
                design.instantiate(site, parent, left, top, controls, visibility)?;
                continue;
            }
            if site.kind == 14 {
                let (frame, objects) = self
                    .frames
                    .get(&site.id)
                    .ok_or("UserForm Frame storage is unavailable")?
                    .as_ref()
                    .map_err(String::clone)?;
                let frame_index = controls.len();
                controls.push(RuntimeControl {
                    state: crate::vba_host::FormControlState::DesignTime,
                    name: site.name.clone(),
                    kind: ControlKind::Frame,
                    parent,
                    caption: frame.caption.clone().unwrap_or_default(),
                    value: String::new(),
                    triple_state: false,
                    group: String::new(),
                    tag: site.tag.clone(),
                    tooltip: site.tooltip.clone(),
                    list: None,
                    editing: TextEditing { font: frame.font.clone(), ..TextEditing::default() },
                    tab_index: site.tab_index,
                    tab_stop: site.tab_stop,
                    picture: None,
                    tabs: None,
                    width: frame.width,
                    height: frame.height,
                    left,
                    top,
                    enabled: true,
                    visible: site.visible,
                });
                frame.append_controls(objects, Some(frame_index), controls, visibility)?;
                continue;
            }
            let bytes = stream.take(site.object_length)?;
            let mut tabs = None;
            let remaining_pixels = || {
                let used: u64 = controls.iter().filter_map(|control| {
                    let (width, height) = control.picture.as_ref()
                        .or(control.editing.caption_picture.as_deref())?.pixel_size;
                    Some(u64::from(width) * u64::from(height))
                }).sum();
                let (w, h) = visibility.background.pixel_size;
                (16 * 1024 * 1024_u64).saturating_sub(used + u64::from(w) * u64::from(h))
            };
            let mut picture = None;
            let mut editing = TextEditing::default();
            let mut bound_column = 1;
            let mut column_count = 1;
            let mut column_widths = Vec::new();
            let mut text_column = -1;
            let mut drop_down_rows = None;
            let mut list_width = 0.;
            let mut option_style = false;
            let mut column_heads = false;
            let mut match_entry = MatchEntry::default();
            let mut multi_selection = 0;
            let mut record = Reader::new(bytes).record(0x0200)?;
            let (kind, caption, value, width, height, enabled, group) = match site.kind {
                12 => {
                    let (rendered, attributes) = image_control::read(bytes, remaining_pixels())?;
                    picture = Some(attributes);
                    rendered
                }
                16 | 47 => {
                    if !site.control_source.is_empty() {
                        editing.source = Some(ControlSource {
                            address: site.control_source.clone(),
                            cell: None,
                        });
                    }
                    read_numeric_control(&mut record, site.kind == 47)?
                }
                17 => {
                    // MS-OFORMS fTakeFocusOnClick denotes the non-default Boolean.
                    let mask = command_button_mask(bytes)?;
                    editing.caption_wrap = Some(caption_wrap(bytes, false)?);
                    let keys = CommandKeys {
                        keep_focus_on_click: mask & COMMAND_KEEP_FOCUS != 0,
                        ..site.command_keys
                    };
                    read_caption_control(
                        &mut record, ControlKind::Button(keys), &COMMAND_FIELDS, COMMAND_ACCELERATOR, &mut editing,
                    )?
                }
                18 => {
                    let (rendered, tab_strip) = tab_strip::read(bytes)?;
                    tabs = Some(tab_strip);
                    rendered
                }
                21 => {
                    editing.caption_wrap = Some(caption_wrap(bytes, true)?);
                    read_caption_control(
                        &mut record, ControlKind::Label, &LABEL_FIELDS, LABEL_ACCELERATOR, &mut editing,
                    )?
                }
                _ if site.refedit && site.streamed => {
                    let (rendered, settings) =
                        read_morph_control(&mut record, ControlKind::RefEdit)?;
                    editing = settings.editing;
                    if !site.control_source.is_empty() {
                        editing.source = Some(ControlSource {
                            address: site.control_source.clone(),
                            cell: None,
                        });
                    }
                    rendered
                }
                23..=28 => {
                    if !matches!(site.kind, 23 | 26 | 28) && !site.control_source.is_empty() {
                        return Err(format!(
                            "UserForm {}.ControlSource binding is unsupported",
                            site.name
                        ));
                    }
                    let kind = match site.kind {
                        23 => ControlKind::TextBox,
                        24 => ControlKind::ListBox,
                        25 => ControlKind::ComboBox { editable: false },
                        26 => ControlKind::CheckBox,
                        27 => ControlKind::OptionButton,
                        _ => ControlKind::ToggleButton,
                    };
                    let (rendered, settings) = read_morph_control(&mut record, kind)?;
                    editing = settings.editing;
                    bound_column = settings.bound_column;
                    column_count = settings.column_count;
                    if settings.column_width_count > 0 {
                        column_widths = read_morph_column_widths(bytes, settings.column_width_count)?;
                    }
                    text_column = settings.text_column;
                    drop_down_rows = settings.drop_down_rows;
                    list_width = settings.list_width;
                    option_style = settings.option_style;
                    column_heads = settings.column_heads;
                    match_entry = settings.match_entry;
                    multi_selection = settings.multi_selection;
                    if !site.control_source.is_empty() {
                        editing.source = Some(ControlSource {
                            address: site.control_source.clone(),
                            cell: None,
                        });
                    }
                    rendered
                }
                kind => {
                    return Err(format!(
                        "UserForm control {} has unsupported class {kind}",
                        site.name
                    ));
                }
            };
            let list = match kind {
                ControlKind::ComboBox { editable: true } => {
                    Some(ListBox::editable(if bound_column == 0 {
                        String::new()
                    } else {
                        value.clone()
                    }))
                }
                ControlKind::ListBox | ControlKind::ComboBox { editable: false } => {
                    Some(ListBox::default())
                }
                _ => None,
            }
            .map(|list| {
                list.with_row_source(&site.row_source)
                    .with_columns(column_count, bound_column)
                    .with_stored_column_widths(column_widths)
                    .with_text_column(text_column)
                    .with_drop_down_rows(drop_down_rows)
                    .with_stored_list_width(list_width)
                    .with_option_style(option_style)
                    .with_column_heads(column_heads)
                    .with_match_entry(match_entry)
                    .with_multi_selection(multi_selection)
            });
            if kind.has_caption_accelerator() {
                editing.caption_picture = caption_picture(bytes, site.kind, remaining_pixels())?;
            }
            if matches!(site.kind, 21 | 23 | 25) {
                editing.text_align = read_control_text_alignment(bytes, site.kind).unwrap_or_default();
            }
            if text_props_font_class(site.kind) && !site.refedit {
                editing.font = read_control_font(bytes, site.kind).ok();
            }
            controls.push(RuntimeControl {
                state: crate::vba_host::FormControlState::DesignTime,
                name: site.name.clone(),
                kind,
                parent,
                caption,
                value,
                triple_state: false,
                group,
                tag: site.tag.clone(),
                tooltip: site.tooltip.clone(),
                list,
                editing,
                tab_index: site.tab_index,
                tab_stop: site.tab_stop,
                tabs,
                picture,
                width,
                height,
                left,
                top,
                enabled,
                visible: site.visible,
            });
        }
        Ok(())
    }

    pub fn position(&self, index: usize) -> Option<(f64, f64)> {
        let offset = self.sites.get(index)?.position?;
        let value = |start: usize| {
            let raw = i32::from_le_bytes(self.bytes[start..start + 4].try_into().unwrap());
            f64::from(raw) * 72. / 2540.
        };
        Some((value(offset), value(offset + 4)))
    }

    pub fn displayed_size(&self) -> Option<(f64, f64)> {
        self.displayed_size_offset
            .map(|_| (self.width, self.height))
    }

    pub(super) fn designer_size(&self) -> (f64, f64) {
        (self.width, self.height)
    }

    pub fn caption(&self) -> Option<&str> {
        self.caption.as_deref().or(self.frame_caption.as_deref())
    }

    pub(super) fn stored_caption(&self) -> Option<&str> {
        self.caption.as_deref()
    }

    pub(super) fn set_frame_text(&mut self, caption: Option<String>, tag: Option<String>) {
        self.frame_caption = caption;
        self.frame_tag = tag;
    }

    pub fn rename_caption(&mut self, caption: &str) -> Result<(), String> {
        if self.caption() == Some(caption) {
            return Ok(());
        }
        if caption.len() > 4096 || caption.contains(['\0', '\r', '\n']) {
            return Err("The UserForm caption is invalid or too long".into());
        }
        let mut encoded: Vec<u8> = caption.encode_utf16().flat_map(u16::to_le_bytes).collect();
        let byte_count = (encoded.len() as u32).to_le_bytes();
        encoded.resize(encoded.len().next_multiple_of(4), 0);
        let bytes = if let Some(layout) = &self.caption_layout {
            let record_size = usize::from(u16::from_le_bytes([self.bytes[2], self.bytes[3]]));
            let adjusted_size = u16::try_from(record_size - layout.bytes.len() + encoded.len())
                .map_err(|_| "The edited UserForm record is too large")?;
            let mut bytes = self.bytes.clone();
            bytes[2..4].copy_from_slice(&adjusted_size.to_le_bytes());
            bytes[layout.length_offset..layout.length_offset + 4].copy_from_slice(&byte_count);
            bytes.splice(layout.bytes.clone(), encoded);
            bytes
        } else {
            self.insert_caption(byte_count, &encoded)?
        };
        let mut edited = Self::read(bytes)?;
        if edited.caption() != Some(caption) {
            return Err(invalid());
        }
        edited.changed = true;
        edited.frame_caption = self.frame_caption.take();
        edited.frames = std::mem::take(&mut self.frames);
        edited.multipages = std::mem::take(&mut self.multipages);
        *self = edited;
        Ok(())
    }

    fn insert_caption(&self, byte_count: [u8; 4], encoded: &[u8]) -> Result<Vec<u8>, String> {
        const CAPTION: usize = 19;

        let mut stream = Reader::new(&self.bytes);
        let mut form = stream.record(0x0400)?;
        let mask = form.word(4)?;
        let mut body = (mask | (1 << CAPTION)).to_le_bytes().to_vec();
        for (bit, &width) in FORM_FIELDS.iter().enumerate() {
            if bit == CAPTION {
                body.resize(body.len().next_multiple_of(4), 0);
                body.extend(byte_count);
            } else if width > 0 && mask & (1 << bit) != 0 {
                let padding = form.take(form.cursor.next_multiple_of(width) - form.cursor)?;
                preserve_field_padding(&mut body, width, padding);
                body.extend_from_slice(form.take(width)?);
            }
        }
        let padding = form.take(form.cursor.next_multiple_of(4) - form.cursor)?;
        preserve_field_padding(&mut body, 4, padding);
        // FormExtraDataBlock stores all three optional pairs before the caption.
        let pairs = (mask & (0b111 << 10)).count_ones() as usize;
        body.extend_from_slice(form.take(pairs * 8)?);
        body.extend_from_slice(encoded);
        body.extend_from_slice(&form.bytes[form.cursor..]);
        let mut bytes = persisted_record(0x0400, &body)?;
        bytes.extend_from_slice(&stream.bytes[stream.cursor..]);
        Ok(bytes)
    }

    fn cycle_layout(&self, target: &CycleTarget) -> Option<(Option<u32>, Option<u32>, &Self)> {
        match target {
            CycleTarget::UserForm => Some((None, None, self)),
            CycleTarget::Frame(name) => {
                let (_, site) = named_site(&self.sites, name).ok()?;
                let (layout, _) = self.frames.get(&site.id)?.as_ref().ok()?;
                Some((Some(site.id), None, layout))
            }
            CycleTarget::Page { multi_page, page_id } => {
                let (_, site) = named_site(&self.sites, multi_page).ok()?;
                let multi_page = self.multipages.get(&site.id)?.as_ref().ok()?;
                let (page, _) = multi_page.pages().find(|(page, _)| page.id == *page_id)?;
                Some((Some(site.id), Some(*page_id), &page.design))
            }
        }
    }

    pub(super) fn cycle_within(&self, target: &CycleTarget) -> Option<bool> {
        Some(self.cycle_layout(target)?.2.cycle_within)
    }

    pub(super) fn edit_cycle(&self, target: &CycleTarget, within: bool) -> Result<SiteDesignChange, String> {
        let (container_id, page_id, layout) = self.cycle_layout(target)
            .ok_or("The UserForm container is unavailable")?;
        let design = layout.cycle_bytes(within)?;
        Ok(SiteDesignChange { container_id, page_id, design })
    }

    fn cycle_bytes(&self, within: bool) -> Result<Vec<u8>, String> {
        const CYCLE: usize = 16;
        if self.cycle_within == within {
            return Ok(self.bytes.clone());
        }
        let value = if within { 2 } else { 0 };
        let mut stream = Reader::new(&self.bytes);
        let mut form = stream.record(0x0400)?;
        let mask = form.word(4)?;
        let mut body = (mask | (1 << CYCLE)).to_le_bytes().to_vec();
        for (bit, &width) in FORM_FIELDS.iter().enumerate() {
            if bit == CYCLE {
                if mask & (1 << CYCLE) != 0 {
                    form.take(1)?;
                }
                body.push(value);
            } else if width > 0 && mask & (1 << bit) != 0 {
                let padding = form.take(form.cursor.next_multiple_of(width) - form.cursor)?;
                preserve_field_padding(&mut body, width, padding);
                body.extend_from_slice(form.take(width)?);
            }
        }
        let padding = form.take(form.cursor.next_multiple_of(4) - form.cursor)?;
        preserve_field_padding(&mut body, 4, padding);
        body.extend_from_slice(&form.bytes[form.cursor..]);
        let mut bytes = persisted_record(0x0400, &body)?;
        bytes.extend_from_slice(&stream.bytes[stream.cursor..]);
        if Self::read(bytes.clone())?.cycle_within != within {
            return Err(invalid());
        }
        Ok(bytes)
    }

    pub fn resize(&mut self, width: f64, height: f64) -> Result<(), String> {
        let offset = self
            .displayed_size_offset
            .ok_or("This UserForm has no editable displayed size")?;
        let replacement = encode_size(width, height)?;
        let bytes = &mut self.bytes[offset..offset + replacement.len()];
        self.changed |= bytes != replacement;
        bytes.copy_from_slice(&replacement);
        (self.width, self.height) = decode_size(&replacement);
        Ok(())
    }

    pub fn move_site(&mut self, index: usize, left: f64, top: f64) -> Result<(), String> {
        let position = self
            .sites
            .get(index)
            .and_then(|site| site.position)
            .ok_or("This control has no editable persisted position")?;
        let encode = |points: f64| {
            let scaled = (points * 2540. / 72.).round();
            if !(-1_000_000. ..=1_000_000.).contains(&scaled) {
                return Err("The UserForm position is outside the supported range".to_string());
            }
            Ok((scaled as i32).to_le_bytes())
        };
        let left = encode(left)?;
        let top = encode(top)?;
        self.changed |= self.bytes[position..position + 4] != left
            || self.bytes[position + 4..position + 8] != top;
        self.bytes[position..position + 4].copy_from_slice(&left);
        self.bytes[position + 4..position + 8].copy_from_slice(&top);
        Ok(())
    }

    pub(super) fn tab_order_state(&self, index: usize) -> Option<(i16, bool, bool)> {
        let (earlier, later) = self.tab_order_neighbors(index)?;
        Some((
            self.sites[index].tab_index,
            earlier.is_some(),
            later.is_some(),
        ))
    }

    pub(super) fn move_tab_order(
        &mut self,
        index: usize,
        direction: TabOrderDirection,
    ) -> Result<(), String> {
        let (earlier, later) = self
            .tab_order_neighbors(index)
            .ok_or("The UserForm control does not have a unique top-level tab index")?;
        let neighbor = match direction {
            TabOrderDirection::Earlier => earlier,
            TabOrderDirection::Later => later,
        }
        .ok_or("The control is already at that end of the tab order")?;
        let current = self.sites[index].tab_index;
        let next = self.sites[neighbor].tab_index;
        let current_offset = self.sites[index].tab_index_offset.ok_or_else(invalid)?;
        let next_offset = self.sites[neighbor].tab_index_offset.ok_or_else(invalid)?;
        for (offset, site_index, value) in [
            (current_offset, index, next),
            (next_offset, neighbor, current),
        ] {
            self.bytes[offset..offset + 2].copy_from_slice(&value.to_le_bytes());
            self.sites[site_index].tab_index = value;
        }
        self.changed = true;
        Ok(())
    }

    fn tab_order_neighbors(&self, index: usize) -> Option<(Option<usize>, Option<usize>)> {
        let order = self.unique_tab_order()?;
        let position = order
            .iter()
            .position(|(_, site_index)| *site_index == index)?;
        let earlier = position.checked_sub(1).map(|previous| order[previous].1);
        let later = order.get(position + 1).map(|(_, next)| *next);
        Some((earlier, later))
    }

    fn unique_tab_order(&self) -> Option<Vec<(i16, usize)>> {
        if self.sites.iter().any(|site| site.depth != 0) {
            return None;
        }
        let mut order = self
            .sites
            .iter()
            .enumerate()
            .filter(|(_, site)| site.tab_index >= 0 && site.tab_index_offset.is_some())
            .map(|(index, site)| (site.tab_index, index))
            .collect::<Vec<_>>();
        order.sort_unstable();
        if order.windows(2).any(|pair| pair[0].0 == pair[1].0) {
            return None;
        }
        Some(order)
    }

    pub(super) fn site_flag(&self, index: usize, flag: SiteFlag) -> Option<bool> {
        let site = self.sites.get(index)?;
        if !self.has_flat_site_records()
            || !site.streamed
            || !matches!(site.kind, 12 | 16..=18 | 21 | 23..=28 | 47)
        {
            return None;
        }
        match flag {
            SiteFlag::Visible => Some(site.visible),
            SiteFlag::TabStop if matches!(site.kind, 16..=18 | 23..=28 | 47) => Some(site.tab_stop),
            SiteFlag::DefaultButton if site.kind == 17 => Some(site.command_keys.default),
            SiteFlag::CancelButton if site.kind == 17 => Some(site.command_keys.cancel),
            _ => None,
        }
    }

    pub(super) fn command_keys(&self, index: usize) -> Option<CommandKeys> {
        Some(CommandKeys {
            default: self.site_flag(index, SiteFlag::DefaultButton)?,
            cancel: self.site_flag(index, SiteFlag::CancelButton)?,
            ..Default::default()
        })
    }

    pub(super) fn set_site_flag(
        &mut self,
        index: usize,
        flag: SiteFlag,
        enabled: bool,
    ) -> Result<(), String> {
        let previous = self
            .site_flag(index, flag)
            .ok_or("The UserForm control does not have that editable property")?;
        if previous == enabled {
            return Ok(());
        }
        self.write_site_flag(index, flag, enabled)
    }

    fn write_site_flag(
        &mut self,
        index: usize,
        flag: SiteFlag,
        enabled: bool,
    ) -> Result<(), String> {
        let site = self.sites.get(index).ok_or_else(invalid)?;
        let mask_offset = site.record.start + 4;
        let mask = u32::from_le_bytes(self.bytes[mask_offset..mask_offset + 4].try_into().unwrap());
        let flags_offset = mask_offset + 4 + 4 * (mask & 0x0f).count_ones() as usize;
        let stored = mask & SITE_FLAGS_PRESENT != 0;
        let flags = if stored {
            u32::from_le_bytes(
                self.bytes[flags_offset..flags_offset + 4]
                    .try_into()
                    .unwrap(),
            )
        } else {
            DEFAULT_SITE_FLAGS
        };
        let updated = if enabled {
            flags | flag.mask()
        } else {
            flags & !flag.mask()
        };
        let needs_field = updated != DEFAULT_SITE_FLAGS;
        let mut bytes = self.bytes.clone();
        if stored != needs_field {
            let old_width = usize::from(stored) * 4;
            let new_width = usize::from(needs_field) * 4;
            // All site properties align to at most four bytes, so inserting
            // the entire field leaves every subsequent property aligned.
            let record_size = u16::try_from(site.record.len() - 4 - old_width + new_width)
                .map_err(|_| "The edited UserForm site record is too large")?;
            let site_data_size = (self.site_data.len() - 8 - old_width + new_width) as u32;
            let record_size_offset = site.record.start + 2;
            bytes[record_size_offset..record_size_offset + 2]
                .copy_from_slice(&record_size.to_le_bytes());
            let site_data_size_offset = self.site_data.start + 4;
            bytes[site_data_size_offset..site_data_size_offset + 4]
                .copy_from_slice(&site_data_size.to_le_bytes());
            let mask = if needs_field {
                mask | SITE_FLAGS_PRESENT
            } else {
                mask & !SITE_FLAGS_PRESENT
            };
            bytes[mask_offset..mask_offset + 4].copy_from_slice(&mask.to_le_bytes());
            bytes.splice(
                flags_offset..flags_offset + old_width,
                updated.to_le_bytes()[..new_width].iter().copied(),
            );
        } else {
            bytes[flags_offset..flags_offset + 4].copy_from_slice(&updated.to_le_bytes());
        }
        if bytes.len() > super::MAX_DIRECTORY_BYTES {
            return Err("The edited UserForm design stream exceeds the size limit".into());
        }
        let mut edited = Self::read(bytes)?;
        let site = &edited.sites[index];
        if match flag {
            SiteFlag::Visible => site.visible,
            SiteFlag::TabStop => site.tab_stop,
            SiteFlag::DefaultButton => site.command_keys.default,
            SiteFlag::CancelButton => site.command_keys.cancel,
        } != enabled
        {
            return Err(invalid());
        }
        edited.changed = true;
        edited.frame_caption = self.frame_caption.take();
        edited.frames = std::mem::take(&mut self.frames);
        edited.multipages = std::mem::take(&mut self.multipages);
        *self = edited;
        Ok(())
    }

    pub(super) fn append_control(
        &self,
        objects: &[u8],
        control: NewControl,
    ) -> Result<(Vec<u8>, Vec<u8>), String> {
        if control.is_container() {
            return Err("A container requires its own UserForm storage".into());
        }
        let (form, _, _, object) = self.append_site(objects, control, &self.site_namespace()?)?;
        Ok((form, append_object(objects, &object)?))
    }

    pub(super) fn append_container(
        &self,
        objects: &[u8],
        control: NewControl,
    ) -> Result<(Vec<u8>, u32, String), String> {
        if !control.is_container() {
            return Err("The selected control has no independent UserForm storage".into());
        }
        let (form, id, name, _) = self.append_site(objects, control, &self.site_namespace()?)?;
        Ok((form, id, name))
    }

    pub(super) fn can_append_in_frame(&self, index: usize) -> bool {
        self.frame_layout(index)
            .is_ok_and(|(design, objects)| design.can_append_child(objects))
    }

    fn can_append_child(&self, objects: &[u8]) -> bool {
        self.has_flat_site_records()
            && self.sites.len() < 1024
            && self.check_object_length(objects).is_ok()
    }

    fn frame_layout(&self, index: usize) -> Result<&(FormDesign, Vec<u8>), String> {
        self.sites
            .get(index)
            .filter(|site| site.kind == 14 && !site.streamed && site.depth == 0)
            .filter(|site| {
                self.sites
                    .iter()
                    .filter(|other| other.id == site.id)
                    .nth(1)
                    .is_none()
            })
            .and_then(|site| self.frames.get(&site.id))
            .ok_or("The selected Frame has no verified control storage")?
            .as_ref()
            .map_err(String::clone)
    }

    pub(super) fn edit_frame_property(
        &self,
        edit: &ControlEdit,
    ) -> Result<Option<(u32, Vec<u8>)>, String> {
        let name = match edit {
            ControlEdit::Text { site, .. } | ControlEdit::Resize { site, .. } => site,
            _ => return Ok(None),
        };
        let mut sites = self
            .sites
            .iter()
            .enumerate()
            .filter(|(_, site)| site.name.eq_ignore_ascii_case(name));
        let Some((index, site)) = sites.next() else {
            return Ok(None);
        };
        if sites.next().is_some() {
            return Err("The selected UserForm control name is ambiguous".into());
        }
        if site.kind != 14 {
            return Ok(None);
        }
        let (layout, _) = self.frame_layout(index)?;
        let mut updated = Self::read(layout.bytes.clone())?;
        match edit {
            ControlEdit::Text { text, .. } => updated.rename_caption(text)?,
            ControlEdit::Resize { width, height, .. } => updated.resize(*width, *height)?,
            _ => unreachable!(),
        }
        if updated.bytes.len() > super::MAX_DIRECTORY_BYTES {
            return Err("The edited Frame design stream exceeds the size limit".into());
        }
        Ok(Some((site.id, updated.bytes)))
    }

    pub(super) fn append_in_frame(
        &self,
        frame: &str,
        control: NewControl,
    ) -> Result<NestedAppend, String> {
        let mut matches = self
            .sites
            .iter()
            .enumerate()
            .filter(|(_, site)| site.name.eq_ignore_ascii_case(frame));
        let index = matches
            .next()
            .map(|(index, _)| index)
            .filter(|index| self.can_append_in_frame(*index) && matches.next().is_none())
            .ok_or("The selected Frame cannot accept an appended control")?;
        let (frame, objects) = self.frame_layout(index)?;
        self.append_nested(self.sites[index].id, frame, objects, None, control)
    }

    fn multi_page_layout(&self, index: usize) -> Option<&multi_page::Design> {
        let site = self.sites.get(index)?;
        if site.kind != 57
            || site.streamed
            || site.depth != 0
            || self
                .sites
                .iter()
                .filter(|other| other.id == site.id)
                .nth(1)
                .is_some()
        {
            return None;
        }
        self.multipages.get(&site.id)?.as_ref().ok()
    }

    #[cfg(test)]
    pub(super) fn editable_pages(&self, index: usize) -> Vec<(u32, &str)> {
        self.page_choices(index)
            .into_iter()
            .filter(|(_, _, can_append)| *can_append)
            .map(|(id, name, _)| (id, name))
            .collect()
    }

    pub(super) fn page_choices(&self, index: usize) -> Vec<(u32, &str, bool)> {
        self.multi_page_layout(index)
            .map_or_else(Vec::new, |layout| {
                layout
                    .pages()
                    .map(|(page, name)| {
                        (page.id, name, page.design.can_append_child(&page.objects))
                    })
                    .collect()
            })
    }

    fn nested_layout(&self, index: usize, page_id: Option<u32>) -> Result<(&Self, &[u8]), String> {
        if let Some(page_id) = page_id {
            let (page, _) = self
                .multi_page_layout(index)
                .and_then(|layout| layout.pages().find(|(page, _)| page.id == page_id))
                .ok_or("The selected MultiPage Page has no verified control storage")?;
            Ok((&page.design, &page.objects))
        } else {
            let (design, objects) = self.frame_layout(index)?;
            Ok((design, objects))
        }
    }

    pub(super) fn nested_geometries(
        &self,
        index: usize,
        page_id: Option<u32>,
    ) -> Vec<ChildGeometry<'_>> {
        let Ok((design, objects)) = self.nested_layout(index, page_id) else {
            return Vec::new();
        };
        let verified_objects = design.check_object_length(objects).is_ok();
        let mut tab_orders = vec![None; design.sites.len()];
        if let Some(order) = design.unique_tab_order() {
            for (position, &(tab_index, site)) in order.iter().enumerate() {
                tab_orders[site] = Some((tab_index, position > 0, position + 1 < order.len()));
            }
        }
        design
            .sites
            .iter()
            .enumerate()
            .filter_map(|(index, site)| {
                if site.depth != 0 {
                    return None;
                }
                let tab_order = tab_orders[index];
                if !site.streamed && tab_order.is_none() {
                    return None;
                }
                let position = site.streamed.then(|| design.position(index)).flatten();
                let removable = verified_objects && design.removable_site(index);
                let text = site
                    .streamed
                    .then(|| design.control_text(objects, index).ok())
                    .flatten();
                let site_text = design.site_text(index);
                if position.is_none()
                    && !removable
                    && text.is_none()
                    && site_text.is_none()
                    && tab_order.is_none()
                {
                    return None;
                }
                Some(ChildGeometry {
                    name: &site.name,
                    position,
                    size: design.control_size(objects, index).ok(),
                    text_options: design.control_text_options(objects, index),
                    removable,
                    text,
                    text_box: site.kind == 23,
                    picture: design.control_picture_state(objects, index),
                    picture_position: design.control_picture_position(objects, index),
                    site_text,
                    source: design.site_source(index),
                    visible: design.site_flag(index, SiteFlag::Visible),
                    tab_stop: design.site_flag(index, SiteFlag::TabStop),
                    tab_order,
                    command_keys: design.control_command_keys(objects, index),
                    caption_wrap: design.control_caption_wrap(objects, index),
                    column_heads: design.control_column_heads(objects, index),
                    accelerator: design.control_accelerator(objects, index),
                    text_alignment: design.control_text_alignment(objects, index),
                    font: design.control_font(objects, index),
                })
            })
            .collect()
    }

    pub(super) fn edit_nested_geometry(
        &self,
        container: &str,
        page_id: Option<u32>,
        child: &str,
        position: (f64, f64),
        size: Option<(f64, f64)>,
    ) -> Result<ChildStreamsChange, String> {
        let (index, parent) = named_site(&self.sites, container)?;
        let (layout, objects) = self.nested_layout(index, page_id)?;
        let (child_index, site) = named_site(&layout.sites, child)?;
        if !site.streamed || site.depth != 0 {
            return Err("The selected nested control has no editable streamed geometry".into());
        }
        let mut design = Self::read(layout.bytes.clone())?;
        design.move_site(child_index, position.0, position.1)?;
        let edited_objects = size
            .map(|(width, height)| layout.set_control_size(objects, child, width, height))
            .transpose()?
            .filter(|edited| edited != objects);
        Ok(ChildStreamsChange {
            parent_id: parent.id,
            design: design.changed.then_some(design.bytes),
            objects: edited_objects,
        })
    }

    pub(super) fn remove_nested_control(
        &self,
        container: &str,
        page_id: Option<u32>,
        child: &str,
    ) -> Result<ChildStreamsChange, String> {
        let (index, parent) = named_site(&self.sites, container)?;
        let (layout, objects) = self.nested_layout(index, page_id)?;
        let (design, objects) = layout.remove_control(objects, child)?;
        Ok(ChildStreamsChange {
            parent_id: parent.id,
            design: Some(design),
            objects: Some(objects),
        })
    }

    pub(super) fn edit_nested_text(
        &self,
        container: &str,
        page_id: Option<u32>,
        child: &str,
        text: &str,
    ) -> Result<ChildStreamsChange, String> {
        let (index, parent) = named_site(&self.sites, container)?;
        let (layout, objects) = self.nested_layout(index, page_id)?;
        let (design, updated_objects) = layout.set_control_text(objects, child, text)?;
        Ok(ChildStreamsChange {
            parent_id: parent.id,
            design: (design != layout.bytes).then_some(design),
            objects: (updated_objects != objects).then_some(updated_objects),
        })
    }

    pub(super) fn control_picture_position(&self, objects: &[u8], index: usize) -> Option<u8> {
        let range = self.streamed_object(objects, index).ok()?;
        let mut record = Reader::new(&objects[range]).record(0x0200).ok()?;
        let (mask, raw, bit) = match self.sites.get(index)?.kind {
            17 => {
                let (mask, values) = record.fields(&COMMAND_FIELDS).ok()?;
                (mask, values[4], 4)
            }
            21 => {
                let (mask, values) = record.fields(&LABEL_FIELDS).ok()?;
                (mask, values[4], 4)
            }
            26..=28 => {
                let (mask, _, values) = read_morph_fields(&mut record).ok()?;
                (mask, values[24], 24)
            }
            _ => return None,
        };
        if mask & (1 << bit) == 0 { Some(7) } else { picture_position(raw) }
    }

    pub(super) fn edit_picture_position(
        &self,
        objects: &[u8],
        target: &ControlTarget,
        position: u8,
    ) -> Result<ControlObjectChange, String> {
        let code = PICTURE_POSITIONS.get(usize::from(position)).ok_or_else(invalid)?;
        let value = (position != 7).then_some(code.to_le_bytes());
        self.edit_target_object(objects, target, |kind, bytes| match kind {
            17 => write_optional_field(bytes, &COMMAND_FIELDS, 4, value),
            21 => write_optional_field(bytes, &LABEL_FIELDS, 4, value),
            26..=28 => write_optional_field(bytes, &MORPH_FIELDS, 24, value),
            _ => Err("Control does not support PicturePosition".into()),
        })
    }

    pub(super) fn edit_picture(
        &self,
        root_objects: &[u8],
        target: &ControlTarget,
        picture: Option<&[u8]>,
    ) -> Result<ControlObjectChange, String> {
        self.edit_target_object(root_objects, target, |kind, bytes| {
            if kind == 12 {
                image_control::set_picture(bytes, picture)
            } else {
                image_control::set_caption_picture(bytes, kind, picture)
            }
        })
    }

    pub(super) fn control_command_keys(&self, objects: &[u8], index: usize) -> Option<CommandKeys> {
        let mut keys = self.command_keys(index)?;
        let (range, _) = self.stored_object_with_size(objects, index).ok()?;
        keys.keep_focus_on_click = command_button_mask(&objects[range]).ok()? & COMMAND_KEEP_FOCUS != 0;
        Some(keys)
    }

    pub(super) fn edit_command_focus(
        &self,
        root_objects: &[u8],
        target: &ControlTarget,
        enabled: bool,
    ) -> Result<ControlObjectChange, String> {
        self.edit_target_object(root_objects, target, |kind, bytes| {
            if kind != 17 {
                return Err("The selected UserForm control is not a CommandButton".into());
            }
            let mut mask = command_button_mask(bytes)?;
            if enabled {
                mask &= !COMMAND_KEEP_FOCUS;
            } else {
                mask |= COMMAND_KEEP_FOCUS;
            }
            let mut edited = bytes.to_vec();
            edited[4..8].copy_from_slice(&mask.to_le_bytes());
            Ok(edited)
        })
    }

    pub(super) fn control_caption_wrap(&self, objects: &[u8], index: usize) -> Option<bool> {
        let kind = self.sites.get(index)?.kind;
        if !matches!(kind, 17 | 21) {
            return None;
        }
        let range = self.streamed_object(objects, index).ok()?;
        caption_wrap(&objects[range], kind == 21).ok()
    }

    pub(super) fn control_accelerator(&self, objects: &[u8], index: usize) -> Option<u16> {
        let kind = self.sites.get(index)?.kind;
        let range = self.streamed_object(objects, index).ok()?;
        let mut record = Reader::new(&objects[range]).record(0x0200).ok()?;
        Some(match kind {
            17 => record.fields(&COMMAND_FIELDS).ok()?.1[COMMAND_ACCELERATOR] as u16,
            21 => record.fields(&LABEL_FIELDS).ok()?.1[LABEL_ACCELERATOR] as u16,
            26..=28 => read_morph_fields(&mut record).ok()?.2[MORPH_ACCELERATOR] as u16,
            _ => return None,
        })
    }

    pub(super) fn edit_accelerator(
        &self,
        objects: &[u8],
        target: &ControlTarget,
        key: u16,
    ) -> Result<ControlObjectChange, String> {
        self.edit_target_object(objects, target, |kind, bytes| match kind {
            17 => write_optional_word(bytes, &COMMAND_FIELDS, COMMAND_ACCELERATOR, key),
            21 => write_optional_word(bytes, &LABEL_FIELDS, LABEL_ACCELERATOR, key),
            26..=28 => write_optional_word(bytes, &MORPH_FIELDS, MORPH_ACCELERATOR, key),
            _ => Err("Control does not support a caption accelerator".into()),
        })
    }

    pub(super) fn edit_caption_wrap(
        &self,
        root_objects: &[u8],
        target: &ControlTarget,
        enabled: bool,
    ) -> Result<ControlObjectChange, String> {
        self.edit_target_object(root_objects, target, |kind, bytes| {
            if !matches!(kind, 17 | 21) {
                return Err("WordWrap requires a Label or CommandButton".into());
            }
            write_caption_wrap(bytes, kind == 21, enabled)
        })
    }

    pub(super) fn control_column_heads(&self, objects: &[u8], index: usize) -> Option<bool> {
        let class = self.sites.get(index)?.kind;
        if !matches!(class, 24 | 25) {
            return None;
        }
        let range = self.streamed_object(objects, index).ok()?;
        text_options::column_heads(&objects[range]).ok()
    }

    pub(super) fn edit_column_heads(
        &self,
        root_objects: &[u8],
        target: &ControlTarget,
        enabled: bool,
    ) -> Result<ControlObjectChange, String> {
        self.edit_target_object(root_objects, target, |class, bytes| {
            if !matches!(class, 24 | 25) {
                return Err("ColumnHeads requires a ListBox or ComboBox".into());
            }
            text_options::write_column_heads(bytes, enabled)
        })
    }

    pub(super) fn control_text_alignment(&self, objects: &[u8], index: usize) -> Option<crate::vba_host::FormTextAlign> {
        let class = self.sites.get(index)?.kind;
        if !matches!(class, 21 | 23 | 25) {
            return None;
        }
        let range = self.streamed_object(objects, index).ok()?;
        read_control_text_alignment(&objects[range], class).ok()
    }

    pub(super) fn edit_text_alignment(
        &self,
        root_objects: &[u8],
        target: &ControlTarget,
        alignment: crate::vba_host::FormTextAlign,
    ) -> Result<ControlObjectChange, String> {
        self.edit_target_object(root_objects, target, |class, bytes| {
            if !matches!(class, 21 | 23 | 25) {
                return Err("TextAlign requires a Label, TextBox or ComboBox".into());
            }
            write_control_text_alignment(bytes, class, alignment)
        })
    }

    pub(super) fn control_font(
        &self,
        objects: &[u8],
        index: usize,
    ) -> Option<crate::vba_host::form_fonts::FormFont> {
        let site = self.sites.get(index)?;
        if site.kind == 14 {
            return self.frame_layout(index).ok()?.0.font();
        }
        if site.kind == 57 {
            return self.multi_page_layout(index)?.font();
        }
        if !text_props_font_class(site.kind) || site.refedit {
            return None;
        }
        let range = self.streamed_object(objects, index).ok()?;
        read_control_font(&objects[range], site.kind).ok()
    }

    pub(super) fn edit_font(
        &self,
        root_objects: &[u8],
        target: &ControlTarget,
        family: &str,
        height_twips: u32,
    ) -> Result<ControlObjectChange, String> {
        let (container, page, layout, name) = self.control_target(target)?;
        let (index, site) = named_site(&layout.sites, name)?;
        if site.kind == 14 {
            let (frame, objects) = layout.frame_layout(index)?;
            return Ok(ControlObjectChange {
                storage_ids: container.into_iter().chain(page).chain([site.id]).collect(),
                design: frame.edit_form_font(family, height_twips)?,
                objects: objects.to_vec(),
            });
        }
        if let Some(multi_page) = layout.multi_page_layout(index) {
            let (design, objects) = multi_page.edit_font(family, height_twips)?;
            return Ok(ControlObjectChange {
                storage_ids: container.into_iter().chain(page).chain([site.id]).collect(),
                design,
                objects,
            });
        }
        self.edit_target_object(root_objects, target, |class, bytes| {
            if !text_props_font_class(class) {
                return Err("This UserForm control does not expose editable fonts".into());
            }
            write_control_font(bytes, class, family, height_twips)
        })
    }

    pub(super) fn font(&self) -> Option<crate::vba_host::form_fonts::FormFont> {
        if self.font_stream.is_empty() {
            Some(Default::default())
        } else {
            self.font.clone()
        }
    }

    pub(super) fn edit_form_font(&self, family: &str, height_twips: u32) -> Result<Vec<u8>, String> {
        validate_font_size_and_name(family, height_twips)?;
        let edited = self.replace_form_font(family, height_twips)?;
        if edited.len() > super::MAX_DIRECTORY_BYTES {
            return Err("The edited UserForm design stream exceeds the size limit".into());
        }
        Ok(edited)
    }

    fn replace_form_font(&self, family: &str, height_twips: u32) -> Result<Vec<u8>, String> {
        let range = self.font_stream.clone();
        if range.is_empty() {
            return self.insert_form_font(family, height_twips);
        }
        if self.font.is_none() {
            return Err("The UserForm contains an unsupported saved font".into());
        }
        let guid_end = range.start + 16;
        if self.bytes[range.start..guid_end] == TEXT_PROPS {
            let mut stream = Reader::new(&self.bytes[guid_end..range.end]);
            return replace_text_props_font(
                &self.bytes, guid_end..range.end, stream.record(0x0200)?, family, height_twips,
            );
        }
        // StdFont uses a length-prefixed single-byte face name. Keep the
        // original record type, character set, weight and effect byte.
        let size = height_twips
            .checked_mul(500)
            .filter(|size| *size <= 655_350_000)
            .ok_or("The height exceeds the StdFont limit")?;
        if !family.is_ascii() || family.len() > 31 {
            return Err("The saved StdFont requires an ASCII name of up to 31 bytes".into());
        }
        let mut edited = self.bytes.clone();
        let size_start = guid_end + 6;
        edited[size_start..size_start + 4].copy_from_slice(&size.to_le_bytes());
        let length = size_start + 4;
        edited[length] = family.len() as u8;
        edited.splice(length + 1..range.end, family.bytes());
        Ok(edited)
    }

    fn insert_form_font(&self, family: &str, height_twips: u32) -> Result<Vec<u8>, String> {
        const FONT: usize = 20;
        let mut stream = Reader::new(&self.bytes);
        let mut form = stream.record(0x0400)?;
        let mask = form.word(4)?;
        if mask >> FORM_FIELDS.len() != 0 {
            return Err("The UserForm contains unknown layout fields".into());
        }
        let mut body = (mask | (1 << FONT)).to_le_bytes().to_vec();
        for (bit, &width) in FORM_FIELDS.iter().enumerate() {
            if bit == FONT {
                body.resize(body.len().next_multiple_of(2), 0);
                body.extend(u16::MAX.to_le_bytes());
            } else if width > 0 && mask & (1 << bit) != 0 {
                let padding = form.take(form.cursor.next_multiple_of(width) - form.cursor)?;
                preserve_field_padding(&mut body, width, padding);
                body.extend_from_slice(form.take(width)?);
            }
        }
        let padding = form.take(form.cursor.next_multiple_of(4) - form.cursor)?;
        preserve_field_padding(&mut body, 4, padding);
        body.extend_from_slice(&form.bytes[form.cursor..]);
        let mut edited = persisted_record(0x0400, &body)?;
        let empty_font = persisted_record(0x0200, &[0; 4])?;
        let font = replace_text_props_font(
            &empty_font, 0..empty_font.len(), Reader::new(&empty_font[4..]), family, height_twips,
        )?;
        let font_start = self.font_stream.start;
        edited.extend_from_slice(&self.bytes[stream.cursor..font_start]);
        edited.extend(TEXT_PROPS);
        edited.extend(font);
        edited.extend_from_slice(&self.bytes[font_start..]);
        Ok(edited)
    }

    pub(super) fn edit_text_options(
        &self,
        root_objects: &[u8],
        target: &ControlTarget,
        options: TextOptions,
    ) -> Result<ControlObjectChange, String> {
        self.edit_target_object(root_objects, target, |kind, bytes| {
            text_options::write(bytes, kind, options)
        })
    }

    fn edit_target_object(
        &self,
        root_objects: &[u8],
        target: &ControlTarget,
        edit: impl FnOnce(u16, &[u8]) -> Result<Vec<u8>, String>,
    ) -> Result<ControlObjectChange, String> {
        let (container_id, page_id, layout, objects, name) = match target {
            ControlTarget::Root(name) => (None, None, self, root_objects, name),
            ControlTarget::Nested {
                container,
                page_id,
                child,
            } => {
                let (index, parent) = named_site(&self.sites, container)?;
                let (layout, objects) = self.nested_layout(index, *page_id)?;
                (Some(parent.id), *page_id, layout, objects, child)
            }
        };
        let (index, site) = named_site(&layout.sites, name)?;
        let (range, size_offset) = layout.stored_object_with_size(objects, index)?;
        let object = edit(site.kind, &objects[range.clone()])?;
        let (design, objects) =
            layout.replace_streamed_object(objects, range, size_offset, &object)?;
        Ok(ControlObjectChange {
            storage_ids: container_id.into_iter().chain(page_id).collect(),
            design,
            objects,
        })
    }

    pub(super) fn control_text_options(&self, objects: &[u8], index: usize) -> Option<TextOptions> {
        let site = self.sites.get(index)?;
        if !matches!(site.kind, 23 | 25) {
            return None;
        }
        let range = self.streamed_object(objects, index).ok()?;
        text_options::read(&objects[range], site.kind).ok()
    }

    pub(super) fn site_text(&self, index: usize) -> Option<(&str, &str)> {
        let site = self.sites.get(index)?;
        (site.depth == 0 && !site.name.is_empty())
            .then_some((site.tag.as_str(), site.tooltip.as_str()))
    }

    pub(super) fn edit_site_text(
        &self,
        target: &ControlTarget,
        tag: &str,
        tooltip: &str,
    ) -> Result<SiteDesignChange, String> {
        let (container_id, page_id, layout, name) = self.control_target(target)?;
        let (index, site) = named_site(&layout.sites, name)?;
        if layout.site_text(index).is_none() {
            return Err("The selected UserForm site has no editable text metadata".into());
        }
        let before = &layout.bytes[site.record.clone()];
        let tagged = set_site_string(before, 1, tag)?;
        let metadata = set_site_string(&tagged, 11, tooltip)?;
        let design = layout.replace_site_record(site, &metadata)?;
        if Self::read(design.clone())?.site_text(index) != Some((tag, tooltip)) {
            return Err(invalid());
        }
        Ok(SiteDesignChange {
            container_id,
            page_id,
            design,
        })
    }

    pub(super) fn site_source(&self, index: usize) -> Option<(SiteBinding, &str)> {
        let site = self.sites.get(index)?;
        if site.depth == 0 && site.streamed {
            match site.kind {
                _ if site.refedit || matches!(site.kind, 16 | 23 | 26 | 28 | 47) => {
                    return Some((SiteBinding::ControlSource, &site.control_source));
                }
                24 | 25 => return Some((SiteBinding::RowSource, &site.row_source)),
                _ => {}
            }
        }
        None
    }

    pub(super) fn edit_site_source(
        &self,
        target: &ControlTarget,
        binding: SiteBinding,
        source: &str,
    ) -> Result<SiteDesignChange, String> {
        let (container_id, page_id, layout, name) = self.control_target(target)?;
        let (index, site) = named_site(&layout.sites, name)?;
        if !layout
            .site_source(index)
            .is_some_and(|(supported, _)| supported == binding)
        {
            return Err(match binding {
                SiteBinding::ControlSource => {
                    "ControlSource is available on TextBox, RefEdit, CheckBox, ToggleButton, SpinButton and ScrollBar controls"
                }
                SiteBinding::RowSource => "RowSource is available on ListBox and ComboBox controls",
            }
            .into());
        }
        let before = &layout.bytes[site.record.clone()];
        // [MS-OFORMS] SitePropMask fields for the two data bindings.
        let field = match binding {
            SiteBinding::ControlSource => 13,
            SiteBinding::RowSource => 14,
        };
        let updated = set_site_string(before, field, source)?;
        let design = layout.replace_site_record(site, &updated)?;
        if Self::read(design.clone())?.site_source(index) != Some((binding, source)) {
            return Err(invalid());
        }
        Ok(SiteDesignChange {
            container_id,
            page_id,
            design,
        })
    }

    pub(super) fn edit_site_flags(
        &self,
        target: &ControlTarget,
        visible: Option<bool>,
        tab_stop: Option<bool>,
    ) -> Result<SiteDesignChange, String> {
        let (container_id, page_id, layout, name) = self.control_target(target)?;
        let (index, _) = named_site(&layout.sites, name)?;
        let mut design = Self::read(layout.bytes.clone())?;
        if let Some(value) = visible {
            design.set_site_flag(index, SiteFlag::Visible, value)?;
        }
        if let Some(value) = tab_stop {
            design.set_site_flag(index, SiteFlag::TabStop, value)?;
        }
        Ok(SiteDesignChange {
            container_id,
            page_id,
            design: design.bytes,
        })
    }

    pub(super) fn edit_command_role(
        &self,
        target: &ControlTarget,
        flag: SiteFlag,
        enabled: bool,
    ) -> Result<Vec<(PathBuf, Vec<u8>)>, String> {
        if !matches!(flag, SiteFlag::DefaultButton | SiteFlag::CancelButton) {
            return Err("The requested UserForm property is not a command button role".into());
        }
        let (container, page, layout, name) = self.control_target(target)?;
        let (index, site) = named_site(&layout.sites, name)?;
        if layout.command_keys(index).is_none() {
            return Err("The selected UserForm control is not an editable CommandButton".into());
        }
        let mut changes = Vec::new();
        if enabled {
            self.collect_command_role_changes(Path::new(""), site, flag, &mut changes)?;
        } else {
            let mut path = PathBuf::new();
            for id in container.into_iter().chain(page) {
                path.push(format!("i{id:02}"));
            }
            let mut design = Self::read(layout.bytes.clone())?;
            design.set_site_flag(index, flag, false)?;
            if design.changed {
                changes.push((path.join("f"), design.bytes));
            }
        }
        Ok(changes)
    }

    fn collect_command_role_changes(
        &self,
        storage: &Path,
        selected: &Site,
        flag: SiteFlag,
        changes: &mut Vec<(PathBuf, Vec<u8>)>,
    ) -> Result<(), String> {
        let mut updated = None;
        for (index, site) in self.sites.iter().enumerate() {
            let enabled = std::ptr::eq(site, selected);
            let current = match flag {
                SiteFlag::DefaultButton => site.command_keys.default,
                SiteFlag::CancelButton => site.command_keys.cancel,
                _ => unreachable!(),
            };
            if current != enabled {
                if site.kind != 17 {
                    return Err("The current button role belongs to an unsupported control".into());
                }
                let design = match &mut updated {
                    Some(design) => design,
                    vacant => vacant.insert(Self::read(self.bytes.clone())?),
                };
                design.set_site_flag(index, flag, enabled)?;
            }
        }
        if let Some(updated) = updated {
            changes.push((storage.join("f"), updated.bytes));
        }
        // The designation applies to the whole form, even when either button is in a Page.
        for (&id, frame) in &self.frames {
            let (frame, _) = frame.as_ref().map_err(String::clone)?;
            frame.collect_command_role_changes(
                &storage.join(format!("i{id:02}")),
                selected,
                flag,
                changes,
            )?;
        }
        for (&id, pages) in &self.multipages {
            let pages = pages.as_ref().map_err(String::clone)?;
            for (page, _) in pages.pages() {
                page.design.collect_command_role_changes(
                    &storage.join(format!("i{id:02}/i{:02}", page.id)),
                    selected,
                    flag,
                    changes,
                )?;
            }
        }
        Ok(())
    }

    pub(super) fn edit_site_tab_order(
        &self,
        target: &ControlTarget,
        direction: TabOrderDirection,
    ) -> Result<SiteDesignChange, String> {
        let (container_id, page_id, layout, name) = self.control_target(target)?;
        let (index, _) = named_site(&layout.sites, name)?;
        let mut design = Self::read(layout.bytes.clone())?;
        design.move_tab_order(index, direction)?;
        Ok(SiteDesignChange {
            container_id,
            page_id,
            design: design.bytes,
        })
    }

    pub(super) fn rename_control(
        &self,
        target: &ControlTarget,
        name: &str,
    ) -> Result<Option<SiteDesignChange>, String> {
        let (container_id, page_id, layout, previous) = self.control_target(target)?;
        let (index, site) = named_site(&layout.sites, previous)?;
        if layout.site_text(index).is_none() {
            return Err("The selected UserForm site has no editable name".into());
        }
        if site.name == name {
            return Ok(None);
        }
        validate_control_name(name)?;
        let mut namespace = SiteNamespace::default();
        self.collect_site_namespace(&mut namespace, Some(site))?;
        if namespace.names.contains(&name.to_lowercase()) {
            return Err("A control on this UserForm already uses that name".into());
        }
        let replacement = set_site_string(&layout.bytes[site.record.clone()], 0, name)?;
        let design = layout.replace_site_record(site, &replacement)?;
        let verified = Self::read(design.clone())?;
        if verified
            .sites
            .get(index)
            .is_none_or(|edited| edited.name != name || edited.id != site.id)
        {
            return Err(invalid());
        }
        Ok(Some(SiteDesignChange {
            container_id,
            page_id,
            design,
        }))
    }

    fn control_target<'a>(
        &'a self,
        target: &'a ControlTarget,
    ) -> Result<(Option<u32>, Option<u32>, &'a FormDesign, &'a str), String> {
        Ok(match target {
            ControlTarget::Root(name) => (None, None, self, name),
            ControlTarget::Nested {
                container,
                page_id,
                child,
            } => {
                let (index, parent) = named_site(&self.sites, container)?;
                let (layout, _) = self.nested_layout(index, *page_id)?;
                (Some(parent.id), *page_id, layout, child)
            }
        })
    }

    fn replace_site_record(&self, site: &Site, record: &[u8]) -> Result<Vec<u8>, String> {
        let mut design = self.bytes.clone();
        let records_size = self.site_data.len() - 8 - site.record.len() + record.len();
        let size_offset = self.site_data.start + 4;
        design[size_offset..size_offset + 4].copy_from_slice(&(records_size as u32).to_le_bytes());
        design.splice(site.record.clone(), record.iter().copied());
        if design.len() > super::MAX_DIRECTORY_BYTES {
            return Err("The edited UserForm design stream exceeds the size limit".into());
        }
        Ok(design)
    }

    pub(super) fn control_picture_state(&self, objects: &[u8], index: usize) -> Option<bool> {
        let class = self.sites.get(index)?.kind;
        let (range, _) = self.stored_object_with_size(objects, index).ok()?;
        if class == 12 {
            return image_control::has_picture(&objects[range]).ok();
        }
        let (_, bit) = caption_picture_field(class)?;
        let mask = Reader::new(&objects[range]).record(0x0200).ok()?.word(4).ok()?;
        Some(mask & (1 << bit) != 0)
    }

    pub(super) fn tab_strip_items(&self, objects: &[u8], index: usize) -> Vec<FormTab> {
        if !self.sites.get(index).is_some_and(|site| site.kind == 18) {
            return Vec::new();
        }
        let Ok(range) = self.streamed_object(objects, index) else {
            return Vec::new();
        };
        tab_strip::read(&objects[range])
            .map(|(_, tabs)| tabs.items)
            .unwrap_or_default()
    }

    pub(super) fn page_tab(&self, index: usize, page_id: u32) -> Option<&FormTab> {
        self.multi_page_layout(index)?.page_tab(page_id)
    }

    pub(super) fn tab_flags_editable(&self, objects: &[u8], index: usize) -> bool {
        self.sites.get(index).is_some_and(|site| site.kind == 18)
            && self
                .streamed_object(objects, index)
                .is_ok_and(|range| tab_strip::flags_editable(&objects[range]))
    }

    pub(super) fn page_flags_editable(&self, index: usize) -> bool {
        self.multi_page_layout(index)
            .is_some_and(multi_page::Design::flags_editable)
    }

    pub(super) fn page_transition(&self, index: usize, page_id: u32) -> Option<(u8, u16)> {
        self.multi_page_layout(index)?.page_transition(page_id)
    }

    pub(super) fn set_page_transition(
        &self,
        container: &str,
        page_id: u32,
        effect: u8,
        period: u16,
        read_properties: impl FnOnce(u32) -> Result<Vec<u8>, String>,
    ) -> Result<(u32, Vec<u8>), String> {
        let (index, site) = named_site(&self.sites, container)?;
        let layout = self
            .multi_page_layout(index)
            .ok_or("The selected MultiPage has no verified control storage")?;
        let properties = read_properties(site.id)?;
        Ok((
            site.id,
            layout.set_page_transition(&properties, page_id, effect, period)?,
        ))
    }

    pub(super) fn append_page(
        &self,
        container: &str,
        read_properties: impl FnOnce(u32) -> Result<Vec<u8>, String>,
    ) -> Result<(u32, Vec<u8>, multi_page::AppendedPage), String> {
        let (index, site) = named_site(&self.sites, container)?;
        let layout = self
            .multi_page_layout(index)
            .ok_or("The selected MultiPage has no verified control storage")?;
        let properties = read_properties(site.id)?;
        let namespace = self.site_namespace()?;
        let mut design = self.bytes.clone();
        let id = allocate_site_id(&mut design, namespace.max_id, 1)?;
        if design.len() > super::MAX_DIRECTORY_BYTES {
            return Err("The edited UserForm design stream exceeds the size limit".into());
        }
        Ok((
            site.id,
            design,
            layout.append_page(&properties, &namespace, id)?,
        ))
    }

    pub(super) fn move_page_order(
        &self,
        container: &str,
        page_id: u32,
        direction: TabOrderDirection,
        read_properties: impl FnOnce(u32) -> Result<Vec<u8>, String>,
    ) -> Result<(u32, Vec<u8>, Vec<u8>), String> {
        let (index, site) = named_site(&self.sites, container)?;
        let layout = self
            .multi_page_layout(index)
            .ok_or("The selected MultiPage has no verified control storage")?;
        let properties = read_properties(site.id)?;
        let (objects, properties) = layout.move_page(&properties, page_id, direction)?;
        Ok((site.id, objects, properties))
    }

    pub(super) fn can_remove_page(&self, index: usize, page_id: u32) -> bool {
        self.multi_page_layout(index)
            .is_some_and(|layout| layout.can_remove_page(page_id))
    }

    pub(super) fn remove_page(
        &self,
        container: &str,
        page_id: u32,
        read_properties: impl FnOnce(u32) -> Result<Vec<u8>, String>,
    ) -> Result<(u32, multi_page::RemovedPage), String> {
        let (index, site) = named_site(&self.sites, container)?;
        let layout = self
            .multi_page_layout(index)
            .ok_or("The selected MultiPage has no verified control storage")?;
        let properties = read_properties(site.id)?;
        Ok((site.id, layout.remove_page(&properties, page_id)?))
    }

    pub(super) fn edit_tab_property(
        &self,
        objects: &[u8],
        target: &TabTarget,
        edit: &TabPropertyEdit,
    ) -> Result<(Option<u32>, Vec<u8>, Vec<u8>), String> {
        match target {
            TabTarget::TabStrip { site, tab } => {
                let (index, _) = named_site(&self.sites, site)?;
                let (design, objects) = self.set_tab_property(objects, index, *tab, edit)?;
                Ok((None, design, objects))
            }
            TabTarget::Page {
                multi_page,
                page_id,
            } => {
                let (index, site) = named_site(&self.sites, multi_page)?;
                let layout = self
                    .multi_page_layout(index)
                    .ok_or("The selected MultiPage has no verified control storage")?;
                let (design, objects) = layout.set_page_property(*page_id, edit)?;
                Ok((Some(site.id), design, objects))
            }
        }
    }

    fn set_tab_property(
        &self,
        objects: &[u8],
        index: usize,
        tab: usize,
        edit: &TabPropertyEdit,
    ) -> Result<(Vec<u8>, Vec<u8>), String> {
        if !self.sites.get(index).is_some_and(|site| site.kind == 18) {
            return Err("The selected UserForm control is not a TabStrip".into());
        }
        let (range, size_offset) = self.stored_object_with_size(objects, index)?;
        let object = edit.apply(&objects[range.clone()], tab)?;
        self.replace_streamed_object(objects, range, size_offset, &object)
    }

    pub(super) fn append_in_page(
        &self,
        multi_page: &str,
        page_id: u32,
        control: NewControl,
    ) -> Result<NestedAppend, String> {
        let mut matches = self
            .sites
            .iter()
            .enumerate()
            .filter(|(_, site)| site.name.eq_ignore_ascii_case(multi_page));
        let (index, site) = matches
            .next()
            .filter(|_| matches.next().is_none())
            .ok_or("The selected MultiPage is missing or ambiguous")?;
        let layout = self
            .multi_page_layout(index)
            .ok_or("The selected MultiPage has no verified control storage")?;
        let (page, _) = layout
            .pages()
            .find(|(page, _)| page.id == page_id)
            .ok_or("The selected MultiPage Page is missing")?;
        self.append_nested(
            site.id,
            &page.design,
            &page.objects,
            Some((page.id, layout.outer_design())),
            control,
        )
    }

    fn append_nested(
        &self,
        id: u32,
        layout: &FormDesign,
        objects: &[u8],
        page: Option<(u32, &FormDesign)>,
        control: NewControl,
    ) -> Result<NestedAppend, String> {
        let namespace = self.site_namespace()?;
        let (design, child_id, name, object) = layout.append_site(objects, control, &namespace)?;
        // Child site IDs share the form namespace. Update ancestor counters
        // without changing their existing site records or object streams.
        let update_counter = |ancestor: &FormDesign| {
            let mut design = ancestor.bytes.clone();
            if allocate_site_id(&mut design, namespace.max_id, control.reserved_site_ids())?
                != child_id
                || design.len() > super::MAX_DIRECTORY_BYTES
            {
                return Err(invalid());
            }
            Ok(design)
        };
        Ok(NestedAppend {
            id,
            parent_design: update_counter(self)?,
            design,
            objects: append_object(objects, &object)?,
            page: page
                .map(|(id, multi_page)| {
                    Ok::<_, String>(PageDestination {
                        id,
                        multi_page_design: update_counter(multi_page)?,
                    })
                })
                .transpose()?,
            container: control.is_container().then_some(AppendedContainer {
                kind: control,
                id: child_id,
                name,
            }),
        })
    }

    fn site_namespace(&self) -> Result<SiteNamespace, String> {
        let mut namespace = SiteNamespace::default();
        self.collect_site_namespace(&mut namespace, None)?;
        Ok(namespace)
    }

    fn collect_site_namespace(
        &self,
        namespace: &mut SiteNamespace,
        except: Option<&Site>,
    ) -> Result<(), String> {
        let (_, _, stored_next) = site_id_layout(&self.bytes);
        namespace.max_id = namespace.max_id.max(stored_next.saturating_sub(1));
        for site in &self.sites {
            if !except.is_some_and(|target| std::ptr::eq(site, target)) {
                namespace.names.insert(site.name.to_lowercase());
            }
            namespace.max_id = namespace.max_id.max(site.id);
        }
        for layout in self.frames.values() {
            let (design, _) = layout.as_ref().map_err(String::clone)?;
            design.collect_site_namespace(namespace, except)?;
        }
        for layout in self.multipages.values() {
            let design = layout.as_ref().map_err(String::clone)?;
            design.collect_site_namespace(namespace, except)?;
        }
        Ok(())
    }

    fn append_site(
        &self,
        objects: &[u8],
        control: NewControl,
        namespace: &SiteNamespace,
    ) -> Result<(Vec<u8>, u32, String, Vec<u8>), String> {
        self.check_object_length(objects)?;

        let (prefix, class_index, flags) = control.site_properties();
        let name = (1..=1024)
            .map(|index| format!("{prefix}{index}"))
            .find(|name| !namespace.names.contains(&name.to_ascii_lowercase()))
            .ok_or("No free UserForm control name")?;
        let mut form = self.bytes[..self.site_data.start].to_vec();
        let id = allocate_site_id(&mut form, namespace.max_id, control.reserved_site_ids())?;
        let tab = self
            .sites
            .iter()
            .map(|site| site.tab_index)
            .max()
            .unwrap_or(-1)
            .max(-1)
            .checked_add(1)
            .ok_or("No free UserForm tab index")?;
        let (length, object) = if control.is_container() {
            (None, Vec::new())
        } else {
            let object = new_control_object(control, &name)?;
            (Some(object.len() as u32), object)
        };
        let site = new_site(&name, id, tab, class_index, flags, length, [423, 423])?;

        let form = self.append_site_record(form, &site)?;
        let verified = FormDesign::read(form.clone())?;
        if !verified.sites.last().is_some_and(|site| {
            site.id == id
                && site.name == name
                && site.kind == class_index
                && site.streamed == length.is_some()
        }) || verified.sites.len() != self.sites.len() + 1
        {
            return Err(invalid());
        }
        Ok((form, id, name, object))
    }

    fn append_site_record(&self, mut form: Vec<u8>, site: &[u8]) -> Result<Vec<u8>, String> {
        if self.sites.len() >= 1024 || !self.has_flat_site_records() {
            return Err("This UserForm site layout cannot accept an appended control".into());
        }
        // A Windows-saved form can compress consecutive sites into one run.
        // Extending that run keeps the alignment bytes in place.
        let depths = &self.bytes[self.site_data.start + 8..self.depths_end];
        let mut input = Reader::new(depths);
        let mut last_packed_count = None;
        while input.cursor < depths.len() {
            let start = input.cursor;
            let (_, count) = site_depth_run(&mut input)?;
            last_packed_count = (input.cursor - start == 3 && count < 127).then_some(start + 1);
        }
        let mut sites = depths.to_vec();
        if let Some(offset) = last_packed_count {
            sites[offset] += 1;
        } else {
            sites.extend([0, 1]);
        }
        self.append_site_padding(&mut sites);
        sites.extend_from_slice(&self.bytes[self.site_records.clone()]);
        sites.resize(sites.len().next_multiple_of(2), 0);
        sites.extend_from_slice(site);
        form.extend(((self.sites.len() + 1) as u32).to_le_bytes());
        form.extend((sites.len() as u32).to_le_bytes());
        form.extend(sites);
        form.extend_from_slice(&self.bytes[self.site_data.end..]);
        if form.len() > super::MAX_DIRECTORY_BYTES {
            return Err("The edited UserForm streams exceed the size limit".into());
        }
        Ok(form)
    }

    pub fn removable_site(&self, index: usize) -> bool {
        self.has_flat_site_records()
            && self
                .sites
                .iter()
                .all(|site| site.record.len().is_multiple_of(2))
            && self.sites.get(index).is_some_and(|site| {
                site.streamed
                    && site.object_length != 0
                    && matches!(site.kind, 12 | 16..=18 | 21 | 23..=28 | 47)
            })
    }

    pub(super) fn remove_control(
        &self,
        objects: &[u8],
        name: &str,
    ) -> Result<(Vec<u8>, Vec<u8>), String> {
        let mut targets = self
            .sites
            .iter()
            .enumerate()
            .filter(|(_, site)| site.name.eq_ignore_ascii_case(name));
        let (index, target) = targets
            .next()
            .ok_or("The selected UserForm control is missing")?;
        if targets.next().is_some() || !self.removable_site(index) {
            return Err("The selected UserForm control layout cannot be removed safely".into());
        }
        self.check_object_length(objects)?;
        let object_start: usize = self.sites[..index]
            .iter()
            .map(|site| site.object_length)
            .sum();
        let object_end = object_start + target.object_length;
        Reader::new(&objects[object_start..object_end]).record(0x0200)?;

        let form = self.remove_site_record(index)?;
        let mut edited_objects = objects[..object_start].to_vec();
        edited_objects.extend_from_slice(&objects[object_end..]);
        Self::read(form.clone())?.check_object_length(&edited_objects)?;
        Ok((form, edited_objects))
    }

    fn remove_site_record(&self, index: usize) -> Result<Vec<u8>, String> {
        let target = self.sites.get(index).ok_or_else(invalid)?;
        if !self.has_flat_site_records()
            || self
                .sites
                .iter()
                .any(|site| !site.record.len().is_multiple_of(2))
        {
            return Err(invalid());
        }
        let raw_depths = &self.bytes[self.site_data.start + 8..self.depths_end];
        let mut input = Reader::new(raw_depths);
        let mut depths = Vec::with_capacity(raw_depths.len());
        let mut first = 0;
        while input.cursor < raw_depths.len() {
            let start = input.cursor;
            let (depth, count) = site_depth_run(&mut input)?;
            if !(first..first + count).contains(&index) {
                depths.extend_from_slice(&raw_depths[start..input.cursor]);
            } else if count == 2 {
                depths.extend([depth, 1]);
            } else if count > 2 {
                depths.extend([depth, 0x80 | (count - 1) as u8, 1]);
            }
            first += count;
        }
        self.append_site_padding(&mut depths);
        let count = (self.sites.len() - 1) as u32;
        let size = (depths.len() + self.site_records.len() - target.record.len()) as u32;
        let mut form = self.bytes[..self.site_data.start].to_vec();
        form.extend(count.to_le_bytes());
        form.extend(size.to_le_bytes());
        form.extend(depths);
        form.extend_from_slice(&self.bytes[self.site_records.start..target.record.start]);
        form.extend_from_slice(&self.bytes[target.record.end..]);
        let verified = Self::read(form.clone())?;
        if verified.sites.len() + 1 != self.sites.len() {
            return Err(invalid());
        }
        Ok(form)
    }

    pub(super) fn control_text(&self, objects: &[u8], index: usize) -> Result<String, String> {
        if self.sites.get(index).is_some_and(|site| site.kind == 14) {
            let (frame, _) = self.frame_layout(index)?;
            return frame
                .caption()
                .map(str::to_owned)
                .ok_or_else(|| "The selected Frame has no editable persisted caption".into());
        }
        let (range, _) = self.text_control_object(objects, index)?;
        Ok(read_control_text_layout(&objects[range], self.sites[index].kind)?.text)
    }

    pub(super) fn control_size(&self, objects: &[u8], index: usize) -> Result<(f64, f64), String> {
        if self.sites.get(index).is_some_and(|site| site.kind == 14) {
            let (frame, _) = self.frame_layout(index)?;
            return frame
                .displayed_size()
                .ok_or_else(|| "The selected Frame has no editable persisted size".into());
        }
        Ok(decode_size(
            &objects[self.control_size_range(objects, index)?],
        ))
    }

    pub(super) fn set_control_size(
        &self,
        objects: &[u8],
        name: &str,
        width: f64,
        height: f64,
    ) -> Result<Vec<u8>, String> {
        let mut targets = self
            .sites
            .iter()
            .enumerate()
            .filter(|(_, site)| site.name.eq_ignore_ascii_case(name));
        let (index, _) = targets
            .next()
            .ok_or("The selected UserForm control is missing")?;
        if targets.next().is_some() {
            return Err("The selected UserForm control name is ambiguous".into());
        }
        let range = self.control_size_range(objects, index)?;
        let mut edited = objects.to_vec();
        edited[range].copy_from_slice(&encode_size(width, height)?);
        Ok(edited)
    }

    fn control_size_range(&self, objects: &[u8], index: usize) -> Result<Range<usize>, String> {
        let range = self.streamed_object(objects, index)?;
        let control = &objects[range.clone()];
        let size_offset = match self.sites[index].kind {
            12 => image_control::size_offset(control)?,
            18 => tab_strip::size_offset(control)?,
            kind @ (17 | 21) => read_control_text_layout(control, kind)?.bytes.end,
            kind @ (16 | 47) => {
                let mut record = Reader::new(control).record(0x0200)?;
                read_numeric_control(&mut record, kind == 47)?;
                4 + record.cursor - 8
            }
            23..=28 => {
                let mut record = Reader::new(control).record(0x0200)?;
                let (low, _, _) = read_morph_fields(&mut record)?;
                if low & (1 << 8) == 0 {
                    return Err(invalid());
                }
                let offset = 4 + record.cursor;
                record.take(8)?;
                offset
            }
            _ => {
                return Err("The UserForm control does not have an editable persisted size".into());
            }
        };
        let start = range.start + size_offset;
        Ok(start..start + 8)
    }

    pub(super) fn set_control_text(
        &self,
        objects: &[u8],
        name: &str,
        text: &str,
    ) -> Result<(Vec<u8>, Vec<u8>), String> {
        let mut targets = self
            .sites
            .iter()
            .enumerate()
            .filter(|(_, site)| site.name.eq_ignore_ascii_case(name));
        let (index, _) = targets
            .next()
            .ok_or("The selected UserForm control is missing")?;
        if targets.next().is_some() || text.contains('\0') || text.len() > 4096 {
            return Err("The UserForm control selection or text is invalid".into());
        }
        let (range, size_offset) = self.text_control_object(objects, index)?;
        let kind = self.sites[index].kind;
        let object = &objects[range.clone()];
        let previous = read_control_text_layout(object, kind)?;
        if previous.text == text {
            return Ok((self.bytes.clone(), objects.to_vec()));
        }
        let mut encoded: Vec<_> = text.encode_utf16().flat_map(u16::to_le_bytes).collect();
        let text_size = encoded.len() as u32;
        encoded.resize(encoded.len().next_multiple_of(4), 0);
        let stored_before = previous.mask & previous.text_bit != 0;
        let stored_after = !encoded.is_empty();
        let old_field_size = usize::from(stored_before) * 4;
        let new_field_size = usize::from(stored_after) * 4;
        let record_size = usize::from(u16::from_le_bytes([object[2], object[3]]));
        let updated_size = u16::try_from(
            record_size - previous.bytes.len() - old_field_size + encoded.len() + new_field_size,
        )
        .map_err(|_| "The edited UserForm control record is too large")?;
        let mut replacement = object[..previous.length_offset].to_vec();
        replacement[2..4].copy_from_slice(&updated_size.to_le_bytes());
        let mask =
            (previous.mask & !previous.text_bit) | if stored_after { previous.text_bit } else { 0 };
        replacement[4..8].copy_from_slice(&mask.to_le_bytes());
        if stored_after {
            replacement.extend(text_size.to_le_bytes());
        }
        replacement.extend_from_slice(
            &object[previous.length_offset + old_field_size..previous.bytes.start],
        );
        replacement.extend(encoded);
        replacement.extend_from_slice(&object[previous.bytes.end..]);
        if read_control_text_layout(&replacement, kind)?.text != text {
            return Err(invalid());
        }
        self.replace_streamed_object(objects, range, size_offset, &replacement)
    }

    fn replace_streamed_object(
        &self,
        objects: &[u8],
        range: Range<usize>,
        size_offset: usize,
        replacement: &[u8],
    ) -> Result<(Vec<u8>, Vec<u8>), String> {
        let mut design = self.bytes.clone();
        design[size_offset..size_offset + 4]
            .copy_from_slice(&(replacement.len() as u32).to_le_bytes());
        let mut edited = objects[..range.start].to_vec();
        edited.extend_from_slice(replacement);
        edited.extend_from_slice(&objects[range.end..]);
        if edited.len() > super::MAX_DIRECTORY_BYTES {
            return Err("The edited UserForm object stream exceeds the size limit".into());
        }
        Self::read(design.clone())?.check_object_length(&edited)?;
        Ok((design, edited))
    }

    fn text_control_object(
        &self,
        objects: &[u8],
        index: usize,
    ) -> Result<(Range<usize>, usize), String> {
        let site = self.sites.get(index).ok_or_else(invalid)?;
        if !matches!(site.kind, 17 | 21 | 23 | 26..=28) {
            return Err("The UserForm control does not have editable text".into());
        }
        self.stored_object_with_size(objects, index)
    }

    fn stored_object_with_size(
        &self,
        objects: &[u8],
        index: usize,
    ) -> Result<(Range<usize>, usize), String> {
        let range = self.streamed_object(objects, index)?;
        let site = &self.sites[index];
        let mask = u32::from_le_bytes(
            self.bytes[site.record.start + 4..site.record.start + 8]
                .try_into()
                .unwrap(),
        );
        if mask & (1 << 5) == 0 {
            return Err(invalid());
        }
        let size_offset = site.record.start + 8 + 4 * (mask & 0x1f).count_ones() as usize;
        Ok((range, size_offset))
    }

    fn streamed_object(&self, objects: &[u8], index: usize) -> Result<Range<usize>, String> {
        let site = self.sites.get(index).ok_or_else(invalid)?;
        if !site.streamed || self.sites.iter().any(|site| site.depth != 0) {
            return Err("The selection is not a top-level streamed UserForm control".into());
        }
        self.check_object_length(objects)?;
        let start: usize = self.sites[..index]
            .iter()
            .map(|site| site.object_length)
            .sum();
        Ok(start..start + site.object_length)
    }

    fn has_flat_site_records(&self) -> bool {
        self.site_records.end == self.site_data.end && self.sites.iter().all(|site| site.depth == 0)
    }

    fn append_site_padding(&self, depths: &mut Vec<u8>) {
        // MS-OFORMS FormSiteData defines ArrayPadding as undefined.
        // Keep any existing bytes that still fit the aligned table.
        let padded = depths.len().next_multiple_of(4);
        let padding = &self.bytes[self.depths_end..self.site_records.start];
        depths.extend_from_slice(&padding[..padding.len().min(padded - depths.len())]);
        depths.resize(padded, 0);
    }

    fn check_object_length(&self, objects: &[u8]) -> Result<(), String> {
        let total = self
            .sites
            .iter()
            .try_fold(0usize, |total, site| total.checked_add(site.object_length));
        if total == Some(objects.len()) {
            Ok(())
        } else {
            Err("The UserForm object stream does not match its control records".into())
        }
    }
}

fn named_site<'a>(sites: &'a [Site], name: &str) -> Result<(usize, &'a Site), String> {
    let name = name.to_lowercase();
    let mut matching = sites
        .iter()
        .enumerate()
        .filter(|(_, site)| site.name.to_lowercase() == name);
    let site = matching
        .next()
        .ok_or("The selected UserForm control is missing")?;
    if matching.next().is_some() {
        return Err("The selected UserForm control name is ambiguous".into());
    }
    Ok(site)
}

fn set_site_string(bytes: &[u8], field: usize, text: &str) -> Result<Vec<u8>, String> {
    if text.contains('\0') || text.encode_utf16().count() > usize::from(u16::MAX) / 2 {
        return Err("The UserForm site text is invalid or too long".into());
    }
    let mut record = Reader::new(bytes).record(0)?;
    let (mask, values) = record.fields(SITE_FIELDS)?;
    if field != 0 {
        record.string(values[0])?; // The Name precedes Tag and ControlTipText.
    }
    if field >= 11 {
        record.string(values[1])?;
        if mask & (1 << 8) != 0 {
            record.take(8)?;
        }
        for &length in &values[11..field] {
            record.string_bytes(length)?;
        }
    }
    let start = 4 + record.cursor;
    if record.string(values[field])? == text {
        return Ok(bytes.to_vec());
    }
    let end = 4 + record.cursor;
    let mut length_offset = 8usize; // Record header and property mask.
    for (index, &width) in SITE_FIELDS[..field].iter().enumerate() {
        if width != 0 && mask & (1 << index) != 0 {
            length_offset = length_offset.next_multiple_of(width) + width;
        }
    }
    length_offset = length_offset.next_multiple_of(4);
    let property = 1u32 << field;
    let stored_before = mask & property != 0;
    let stored_after = !text.is_empty();
    let old_width = usize::from(stored_before) * 4;
    let new_width = usize::from(stored_after) * 4;
    let mut encoded: Vec<_> = text.encode_utf16().flat_map(u16::to_le_bytes).collect();
    let length = encoded.len() as u32;
    encoded.resize(encoded.len().next_multiple_of(4), 0);
    let record_size =
        u16::try_from(record.bytes.len() - (end - start) - old_width + encoded.len() + new_width)
            .map_err(|_| "The edited UserForm site record is too large")?;
    let updated_mask = (mask & !property) | if stored_after { property } else { 0 };
    let mut updated = bytes[..length_offset].to_vec();
    updated[2..4].copy_from_slice(&record_size.to_le_bytes());
    updated[4..8].copy_from_slice(&updated_mask.to_le_bytes());
    if stored_after {
        updated.extend(length.to_le_bytes());
    }
    updated.extend_from_slice(&bytes[length_offset + old_width..start]);
    updated.extend(encoded);
    updated.extend_from_slice(&bytes[end..]);
    Ok(updated)
}

const CONTROL_CAPTION: u32 = 1 << 3;

struct ControlTextLayout {
    mask: u32,
    text_bit: u32,
    length_offset: usize,
    bytes: Range<usize>,
    text: String,
}

fn read_control_text_layout(bytes: &[u8], kind: u16) -> Result<ControlTextLayout, String> {
    let mut record = Reader::new(bytes).record(0x0200)?;
    if matches!(kind, 23 | 26..=28) {
        return read_morph_text_layout(&mut record, kind);
    }
    let (mask, caption_length) = match kind {
        17 => record
            .fields(&COMMAND_FIELDS)
            .map(|(mask, values)| (mask, values[3]))?,
        21 => record
            .fields(&LABEL_FIELDS)
            .map(|(mask, values)| (mask, values[3]))?,
        _ => return Err(invalid()),
    };
    if mask & (1 << 5) == 0 {
        return Err(invalid());
    }
    let start = 4 + record.cursor;
    let text = record.string(caption_length)?;
    let end = 4 + record.cursor;
    record.take(8)?; // Size follows the padded Caption.
    Ok(ControlTextLayout {
        mask,
        text_bit: CONTROL_CAPTION,
        length_offset: 8 + 4 * (mask & 0b111).count_ones() as usize,
        bytes: start..end,
        text,
    })
}

fn read_morph_text_layout(record: &mut Reader<'_>, kind: u16) -> Result<ControlTextLayout, String> {
    const VALUE_FIELD: usize = 22;
    const CAPTION_FIELD: usize = 23;
    let (low, _, values) = read_morph_fields(record)?;
    let display_style = if low & (1 << 6) == 0 { 1 } else { values[6] };
    if low & (1 << 8) == 0 || display_style != u32::from(kind - 22) {
        return Err(invalid());
    }
    let field = if kind == 23 {
        VALUE_FIELD
    } else {
        CAPTION_FIELD
    };
    let mut length_offset = 12usize; // Stream record header and 64-bit property mask.
    for (index, &width) in MORPH_FIELDS[..field].iter().enumerate() {
        if width != 0 && low & (1 << index) != 0 {
            length_offset = length_offset.next_multiple_of(width) + width;
        }
    }
    record.take(8)?;
    // Choice controls store Caption after their independent Value field.
    if field == CAPTION_FIELD {
        record.string(values[VALUE_FIELD])?;
    }
    let start = 4 + record.cursor;
    let text = record.string(values[field])?;
    Ok(ControlTextLayout {
        mask: low,
        text_bit: 1 << field,
        length_offset: length_offset.next_multiple_of(4),
        bytes: start..4 + record.cursor,
        text,
    })
}

fn site_depth_run(records: &mut Reader<'_>) -> Result<(u8, usize), String> {
    let depth = records.word(1)? as u8;
    let flags = records.word(1)?;
    let count = if flags & 0x80 == 0 {
        (flags == 1).then_some(1)
    } else {
        let count = flags & 0x7f;
        (count != 0 && records.word(1)? == 1).then_some(count as usize)
    };
    Ok((depth, count.ok_or_else(invalid)?))
}

fn allocate_site_id(form: &mut Vec<u8>, highest_site_id: u32, count: u32) -> Result<u32, String> {
    let (mask, offset, stored_next) = site_id_layout(form);
    let id = highest_site_id
        .checked_add(1)
        .map(|next| next.max(stored_next))
        .filter(|next| *next < i32::MAX as u32)
        .ok_or("No free UserForm control identifier")?;
    let following = id
        .checked_add(count)
        .filter(|next| *next <= i32::MAX as u32)
        .ok_or("No free UserForm control identifier")?
        .to_le_bytes();
    if mask & (1 << 3) != 0 {
        form[offset..offset + 4].copy_from_slice(&following);
    } else {
        let size = u16::from_le_bytes(form[2..4].try_into().unwrap())
            .checked_add(4)
            .ok_or("The edited UserForm record is too large")?;
        form[2..4].copy_from_slice(&size.to_le_bytes());
        form[4..8].copy_from_slice(&(mask | (1 << 3)).to_le_bytes());
        form.splice(offset..offset, following);
    }
    Ok(id)
}

fn site_id_layout(form: &[u8]) -> (u32, usize, u32) {
    let mask = u32::from_le_bytes(form[4..8].try_into().unwrap());
    let offset = 8 + 4 * (mask & 0b110).count_ones() as usize;
    let stored_next = if mask & (1 << 3) == 0 {
        1
    } else {
        u32::from_le_bytes(form[offset..offset + 4].try_into().unwrap())
    };
    (mask, offset, stored_next)
}

fn append_object(objects: &[u8], object: &[u8]) -> Result<Vec<u8>, String> {
    if objects.len().saturating_add(object.len()) > super::MAX_DIRECTORY_BYTES {
        return Err("The edited UserForm streams exceed the size limit".into());
    }
    let mut edited_objects = objects.to_vec();
    edited_objects.extend_from_slice(object);
    Ok(edited_objects)
}

fn new_control_object(control: NewControl, name: &str) -> Result<Vec<u8>, String> {
    let size = encode_size(72., 18.)?;
    let body = match control {
        NewControl::Image => return image_control::empty(encode_size(72., 72.)?),
        NewControl::TabStrip => {
            let tabs = ["Tab1", "Tab2"];
            return tab_strip::new_control(encode_size(144., 90.)?, tabs, tabs);
        }
        NewControl::TextBox => {
            // MorphData uses the default text display style and empty value.
            // Editable must be set for TextBox but is not in the default flags.
            let mut body = (1u64 | (1 << 8) | (1 << 31)).to_le_bytes().to_vec();
            body.extend(MORPH_TEXT_FLAGS.to_le_bytes());
            body.extend(size);
            body
        }
        NewControl::CommandButton | NewControl::Label => {
            // CommandButton and Label share the Caption and Size layout.
            let mut body = ((1u32 << 3) | (1 << 5)).to_le_bytes().to_vec();
            body.extend((0x8000_0000 | name.len() as u32).to_le_bytes());
            body.extend_from_slice(name.as_bytes());
            body.resize(body.len().next_multiple_of(4), 0);
            body.extend(size);
            body
        }
        NewControl::CheckBox => choice_control_body(4, name, size),
        NewControl::OptionButton => choice_control_body(5, name, size),
        NewControl::ToggleButton => choice_control_body(6, name, size),
        NewControl::ComboBox => {
            // Persist the editable style, MatchEntryComplete and an always
            // visible drop button. BoundColumn and ColumnCount default to 1.
            let mask = 1u64 | (1 << 6) | (1 << 8) | (1 << 16) | (1 << 18) | (1 << 31);
            let mut body = mask.to_le_bytes().to_vec();
            let flags = MORPH_TEXT_FLAGS & !(1 << 11);
            body.extend(flags.to_le_bytes());
            body.extend([3, 1, 2, 0]);
            body.extend(size);
            body
        }
        NewControl::ListBox => {
            // DisplayStyleList and MatchEntryComplete. The list is initially
            // empty and uses one column with single selection.
            let mask = (1u64 << 6) | (1 << 8) | (1 << 16) | (1 << 31);
            let mut body = mask.to_le_bytes().to_vec();
            body.extend([2, 1, 0, 0]);
            body.extend(encode_size(72., 54.)?);
            body
        }
        NewControl::SpinButton | NewControl::ScrollBar => {
            let height = if matches!(control, NewControl::SpinButton) {
                36.
            } else {
                72.
            };
            // Numeric controls persist Size and use the file defaults for
            // range, increments and automatic orientation. They have no TextProps.
            let mut body = (1u32 << 3).to_le_bytes().to_vec();
            body.extend(encode_size(18., height)?);
            return persisted_record(0x0200, &body);
        }
        NewControl::Frame | NewControl::MultiPage => {
            return Err("A container requires its own UserForm storage".into());
        }
    };
    let mut object = persisted_record(0x0200, &body)?;
    // Newly added controls use the default TextProps.
    object.extend(persisted_record(0x0200, &[0; 4])?);
    Ok(object)
}

fn choice_control_body(style: u8, caption: &str, size: [u8; 8]) -> Vec<u8> {
    // MorphData DisplayStyle, Size, Value, Caption and the required reserved bit.
    let mask = (1u64 << 6) | (1 << 8) | (1 << 22) | (1 << 23) | (1 << 31);
    let mut body = mask.to_le_bytes().to_vec();
    body.extend([style, 0, 0, 0]);
    body.extend(0x8000_0001u32.to_le_bytes());
    body.extend((0x8000_0000 | caption.len() as u32).to_le_bytes());
    body.extend(size);
    // A zero-length value is indeterminate. Persist the cleared state.
    body.extend([b'0', 0, 0, 0]);
    body.extend_from_slice(caption.as_bytes());
    body.resize(body.len().next_multiple_of(4), 0);
    body
}

fn new_site(
    name: &str,
    id: u32,
    tab: i16,
    class_index: u16,
    flags: u32,
    length: Option<u32>,
    position: [i32; 2],
) -> Result<Vec<u8>, String> {
    // Site fields in property order, then the compressed name and position.
    let mut mask = (1u32 << 0) | (1 << 2) | (1 << 4) | (1 << 6) | (1 << 7) | (1 << 8);
    if length.is_some() {
        mask |= 1 << 5;
    }
    let mut site = mask.to_le_bytes().to_vec();
    for field in [0x8000_0000 | name.len() as u32, id, flags]
        .into_iter()
        .chain(length)
    {
        site.extend(field.to_le_bytes());
    }
    site.extend(tab.to_le_bytes());
    site.extend(class_index.to_le_bytes());
    site.extend(name.as_bytes());
    site.resize(site.len().next_multiple_of(4), 0);
    for coordinate in position {
        site.extend(coordinate.to_le_bytes());
    }
    persisted_record(0, &site)
}

fn preserve_field_padding(data: &mut Vec<u8>, width: usize, original: &[u8]) {
    let end = data.len().next_multiple_of(width);
    data.extend_from_slice(&original[..original.len().min(end - data.len())]);
    data.resize(end, 0);
}

fn persisted_record(version: u16, body: &[u8]) -> Result<Vec<u8>, String> {
    let size = u16::try_from(body.len()).map_err(|_| invalid())?;
    let mut record = version.to_le_bytes().to_vec();
    record.extend(size.to_le_bytes());
    record.extend_from_slice(body);
    Ok(record)
}

fn swap_record_ranges(bytes: &mut [u8], first: Range<usize>, second: Range<usize>) {
    let mut edited = Vec::with_capacity(second.end - first.start);
    edited.extend_from_slice(&bytes[second.clone()]);
    edited.extend_from_slice(&bytes[first.end..second.start]);
    edited.extend_from_slice(&bytes[first.clone()]);
    bytes[first.start..second.end].copy_from_slice(&edited);
}

const COMMAND_KEEP_FOCUS: u32 = 1 << 9;

fn command_button_mask(bytes: &[u8]) -> Result<u32, String> {
    Reader::new(bytes).record(0x0200)?.packed_word(4)
}

// Both Caption controls store VariousPropertyBits after their optional 32-bit colors.
const CAPTION_FLAGS_PRESENT: u32 = 1 << 2;
const CAPTION_WORD_WRAP: u32 = 1 << 23;

fn caption_flag_slot(bytes: &[u8]) -> Result<(u32, usize, Option<u32>), String> {
    let mut record = Reader::new(bytes).record(0x0200)?;
    let mask = record.word(4)?;
    record.take((mask & 3).count_ones() as usize * 4)?;
    let offset = 4 + record.cursor;
    let flags = if mask & CAPTION_FLAGS_PRESENT != 0 { Some(record.word(4)?) } else { None };
    Ok((mask, offset, flags))
}

fn default_caption_flags(label: bool) -> u32 {
    0x1b | if label { CAPTION_WORD_WRAP } else { 0 }
}

fn caption_wrap(bytes: &[u8], label: bool) -> Result<bool, String> {
    let (_, _, flags) = caption_flag_slot(bytes)?;
    Ok(flags.unwrap_or_else(|| default_caption_flags(label)) & CAPTION_WORD_WRAP != 0)
}

fn write_caption_wrap(bytes: &[u8], label: bool, enabled: bool) -> Result<Vec<u8>, String> {
    let (mut mask, offset, flags) = caption_flag_slot(bytes)?;
    let default = default_caption_flags(label);
    let before = flags.unwrap_or(default);
    let after = (before & !CAPTION_WORD_WRAP) | if enabled { CAPTION_WORD_WRAP } else { 0 };
    let mut edited = bytes.to_vec();
    if before == after {
        return Ok(edited);
    }
    match flags {
        Some(_) if after == default => {
            edited.drain(offset..offset + 4);
            mask &= !CAPTION_FLAGS_PRESENT;
        }
        Some(_) => edited[offset..offset + 4].copy_from_slice(&after.to_le_bytes()),
        None => {
            edited.splice(offset..offset, after.to_le_bytes());
            mask |= CAPTION_FLAGS_PRESENT;
        }
    }
    let old_size = i64::from(u16::from_le_bytes([bytes[2], bytes[3]]));
    let size = u16::try_from(old_size + edited.len() as i64 - bytes.len() as i64)
        .map_err(|_| invalid())?;
    edited[2..4].copy_from_slice(&size.to_le_bytes());
    edited[4..8].copy_from_slice(&mask.to_le_bytes());
    Ok(edited)
}

const COMMAND_FIELDS: [usize; 11] = [4, 4, 4, 4, 4, 0, 1, 2, 2, 0, 2];
const LABEL_FIELDS: [usize; 13] = [4, 4, 4, 4, 4, 0, 1, 4, 2, 2, 2, 2, 2];
const COMMAND_ACCELERATOR: usize = 8;
const LABEL_ACCELERATOR: usize = 11;

fn write_optional_word(
    bytes: &[u8],
    fields: &[usize],
    target: usize,
    key: u16,
) -> Result<Vec<u8>, String> {
    write_optional_field(bytes, fields, target, (key != 0).then_some(key.to_le_bytes()))
}

fn write_optional_field<const N: usize>(
    bytes: &[u8],
    fields: &[usize],
    target: usize,
    value: Option<[u8; N]>,
) -> Result<Vec<u8>, String> {
    let mut record = Reader::new(bytes).record(0x0200)?;
    // MorphData has a second mask word, including the GroupName string descriptor.
    let mut old_mask = u64::from(record.word(4)?);
    if fields.len() > 32 {
        old_mask |= u64::from(record.word(4)?) << 32;
    }
    if old_mask >> fields.len() != 0 || fields.get(target) != Some(&N) {
        return Err(invalid());
    }
    let target_bit = 1_u64 << target;
    let mask = if value.is_none() { old_mask & !target_bit } else { old_mask | target_bit };
    let mut edited = bytes[..4 + record.cursor].to_vec();
    edited[4..].copy_from_slice(&mask.to_le_bytes()[..record.cursor]);
    for (index, &width) in fields.iter().enumerate() {
        if width == 0 {
            continue;
        }
        let (padding, data) = if old_mask & (1 << index) != 0 {
            let padding = record.take(record.cursor.next_multiple_of(width) - record.cursor)?;
            (padding, record.take(width)?)
        } else {
            (&[][..], &[][..])
        };
        if mask == old_mask && index == target {
            let mut copy = bytes.to_vec();
            if let Some(value) = value {
                let end = 4 + record.cursor;
                copy[end - N..end].copy_from_slice(&value);
            }
            return Ok(copy);
        }
        if mask & (1 << index) == 0 {
            continue;
        }
        preserve_field_padding(&mut edited, width, padding);
        if index == target {
            edited.extend_from_slice(&value.ok_or_else(invalid)?);
        } else {
            edited.extend_from_slice(data);
        }
    }
    let padding = record.take(record.cursor.next_multiple_of(4) - record.cursor)?;
    preserve_field_padding(&mut edited, 4, padding);
    let tail = &bytes[4 + record.cursor..];
    let size = u16::try_from(edited.len() - 4 + record.bytes.len() - record.cursor)
        .map_err(|_| invalid())?;
    edited[2..4].copy_from_slice(&size.to_le_bytes());
    edited.extend_from_slice(tail);
    Ok(edited)
}
const SPIN_FIELDS: [usize; 15] = [4, 4, 4, 0, 0, 4, 4, 4, 4, 4, 4, 4, 4, 2, 1];
const SCROLL_FIELDS: [usize; 17] = [4, 4, 4, 0, 1, 4, 4, 4, 0, 4, 4, 4, 4, 4, 2, 4, 2];
const MORPH_ACCELERATOR: usize = 29;
const MORPH_FIELDS: [usize; 33] = [
    4, 4, 4, 4, 1, 1, 1, 1, 0, 2, 4, 2, 2, 2, 2, 2, 1, 1, 1, 0, 1, 1, 4, 4, 4, 4, 4, 2, 2, 2, 0, 0,
    4,
];

fn to_points(raw: u32) -> f64 {
    f64::from(raw as i32) * 72. / 2540.
}

fn encode_size(width: f64, height: f64) -> Result<[u8; 8], String> {
    let mut bytes = [0; 8];
    for (field, points) in bytes.chunks_exact_mut(4).zip([width, height]) {
        let scaled = (points * 2540. / 72.).round();
        if !(1. ..=1_000_000.).contains(&scaled) {
            return Err("The UserForm dimensions are outside the supported range".into());
        }
        field.copy_from_slice(&(scaled as i32).to_le_bytes());
    }
    Ok(bytes)
}

fn decode_size(bytes: &[u8]) -> (f64, f64) {
    (
        to_points(u32::from_le_bytes(bytes[..4].try_into().unwrap())),
        to_points(u32::from_le_bytes(bytes[4..8].try_into().unwrap())),
    )
}

type ControlRendering = (ControlKind, String, String, f64, f64, bool, String);

fn read_numeric_control(
    record: &mut Reader<'_>,
    scrollbar: bool,
) -> Result<ControlRendering, String> {
    let mask = record.word(4)?;
    let (small_change, orientation, delay) = if scrollbar {
        (11, 13, 15)
    } else {
        (10, 11, 12)
    };
    let field_sizes: &[usize] = if scrollbar {
        &SCROLL_FIELDS
    } else {
        &SPIN_FIELDS
    };
    let unused = if scrollbar { 8 } else { 4 };
    if mask & (1 << 3) == 0 || mask & (1 << unused) != 0 || mask >> field_sizes.len() != 0 {
        return Err(invalid());
    }
    let mut data = [0; SCROLL_FIELDS.len()];
    for (index, &field_size) in field_sizes.iter().enumerate() {
        if field_size != 0 && mask & (1 << index) != 0 {
            data[index] = record.word(field_size)? as i32;
        }
    }
    record.align(4)?;
    let field = |index, default| {
        if mask & (1u32 << index) != 0 {
            data[index]
        } else {
            default
        }
    };
    let defaults = NumericControl::msforms_defaults(scrollbar);
    let settings = NumericControl {
        min: field(5, defaults.min),
        max: field(6, defaults.max),
        small_change: field(small_change, defaults.small_change),
        large_change: defaults.large_change.map(|default| field(12, default)),
        orientation: field(orientation, defaults.orientation),
        delay: field(delay, defaults.delay),
    };
    let value = field(7, 0);
    let width = to_points(record.word(4)?);
    let height = to_points(record.word(4)?);
    if !settings.bounds().contains(&value) || !(-1..=1).contains(&settings.orientation) {
        return Err(invalid());
    }
    Ok((
        ControlKind::Numeric(settings),
        String::new(),
        value.to_string(),
        width,
        height,
        field(2, 0x1b) & 2 != 0,
        String::new(),
    ))
}

fn read_morph_fields(
    record: &mut Reader<'_>,
) -> Result<(u32, u32, [u32; MORPH_FIELDS.len()]), String> {
    let low = record.word(4)?;
    let high = record.word(4)?;
    if high & !1 != 0 {
        return Err(invalid());
    }
    let values = record.fields_for_mask(u64::from(low) | u64::from(high) << 32, &MORPH_FIELDS)?;
    Ok((low, high, values))
}

fn read_site_class_id(mut record: Reader<'_>) -> Option<[u8; 16]> {
    let mask = record.word(4).ok()?;
    if mask & 1 == 0 {
        return None;
    }
    record
        .fields_for_mask(mask.into(), &CLASS_INFO_FIELDS)
        .ok()?;
    record.take(16).ok()?.try_into().ok()
}

const MORPH_DEFAULT_FLAGS: u32 = 0x2c80_081b;
const MORPH_TEXT_FLAGS: u32 = MORPH_DEFAULT_FLAGS | (1 << 14);
const MORPH_ENTER_KEY: u32 = 1 << 20;
const MORPH_ENTER_FIELD: u32 = 1 << 21;
const MORPH_TAB_KEY: u32 = 1 << 22;
const MORPH_COLUMN_HEADS: u32 = 1 << 10;
const MORPH_WORD_WRAP: u32 = 1 << 23;
const MORPH_AUTO_TAB: u32 = 1 << 30;
const MORPH_MULTI_LINE: u32 = 1 << 31;

struct MorphSettings {
    editing: TextEditing,
    bound_column: i16,
    column_count: i16,
    column_width_count: usize,
    text_column: i16,
    drop_down_rows: Option<u32>,
    list_width: f64,
    option_style: bool,
    column_heads: bool,
    match_entry: MatchEntry,
    multi_selection: u8,
}

const TEXT_PROPS_FIELDS: [usize; 8] = [4, 4, 4, 0, 1, 1, 1, 2];
const PARAGRAPH_ALIGN: u32 = 1 << 6;
const FONT_NAME: u32 = 1;
const FONT_HEIGHT: u32 = 1 << 2;
pub(super) const MAX_FONT_HEIGHT_TWIPS: u32 = 4_294_967;

fn text_props_font_class(class: u16) -> bool {
    matches!(class, 17 | 18 | 21 | 23..=28)
}

fn control_text_props(bytes: &[u8], class: u16) -> Result<(std::ops::Range<usize>, Reader<'_>), String> {
    let mut stream = Reader::new(bytes);
    let mask = stream.record(0x0200)?.word(4)?;
    let pictures: &[u8] = match class {
        17 => &[7, 8],
        18 => &[24],
        21 => &[10, 12],
        _ => &[27, 28],
    };
    for bit in pictures {
        if mask & (1 << bit) != 0 {
            stream.skip_picture()?;
        }
    }
    let start = stream.cursor;
    let text = stream.record(0x0200)?;
    Ok((start..stream.cursor, text))
}

fn read_control_font(bytes: &[u8], class: u16) -> Result<crate::vba_host::form_fonts::FormFont, String> {
    let (_, text) = control_text_props(bytes, class)?;
    text_props_font(text)
}

fn text_props_font(mut text: Reader<'_>) -> Result<crate::vba_host::form_fonts::FormFont, String> {
    use crate::vba_host::form_fonts::FormFont;

    let (mask, fields) = text.fields(&TEXT_PROPS_FIELDS)?;
    let mut font = FormFont::default();
    if mask & FONT_NAME != 0 {
        font.family = text.string(fields[0])?;
    }
    if mask & FONT_HEIGHT != 0 {
        if fields[2] > MAX_FONT_HEIGHT_TWIPS {
            return Err(invalid());
        }
        font.size = i64::from(fields[2]) * 500;
    }
    if mask & (1 << 4) != 0 {
        font.charset = fields[4] as i16;
    }
    if mask & (1 << 7) != 0 {
        font.weight = fields[7] as i16;
    }
    let effects = fields[1];
    if effects & 1 != 0 {
        font.weight = font.weight.max(700);
    }
    font.italic = effects & 2 != 0;
    font.underline = effects & 4 != 0;
    font.strikethrough = effects & 8 != 0;
    Ok(font)
}

fn write_control_font(
    bytes: &[u8],
    class: u16,
    family: &str,
    height_twips: u32,
) -> Result<Vec<u8>, String> {
    validate_font_size_and_name(family, height_twips)?;
    let (range, text) = control_text_props(bytes, class)?;
    replace_text_props_font(bytes, range, text, family, height_twips)
}

fn validate_font_size_and_name(family: &str, height_twips: u32) -> Result<(), String> {
    if family.trim().is_empty() || family.contains('\0') || family.encode_utf16().count() > 256
        || !(1..=MAX_FONT_HEIGHT_TWIPS).contains(&height_twips)
    {
        return Err("Invalid UserForm font name or height".into());
    }
    Ok(())
}

fn replace_text_props_font(
    bytes: &[u8],
    range: Range<usize>,
    mut text: Reader<'_>,
    family: &str,
    height_twips: u32,
) -> Result<Vec<u8>, String> {
    let (mask, mut fields) = text.fields(&TEXT_PROPS_FIELDS)?;
    if mask & !0xf7 != 0 {
        return Err("The UserForm contains unknown text properties".into());
    }
    let old_extra_block = text.cursor;
    let old_name = if mask & FONT_NAME != 0 {
        text.string(fields[0])?
    } else {
        crate::vba_host::form_fonts::FormFont::default().family
    };
    let old_height = if mask & FONT_HEIGHT != 0 { fields[2] } else { 160 };
    if family == old_name && height_twips == old_height {
        return Ok(bytes.to_vec());
    }
    let mut new_mask = mask;
    let mut name = text.bytes[old_extra_block..text.cursor].to_vec();
    if family != old_name {
        name = family.encode_utf16().flat_map(u16::to_le_bytes).collect();
        fields[0] = name.len() as u32;
        name.resize(name.len().next_multiple_of(4), 0);
        new_mask |= FONT_NAME;
    }
    if height_twips != old_height {
        fields[2] = height_twips;
        new_mask |= FONT_HEIGHT;
    }
    let mut body = new_mask.to_le_bytes().to_vec();
    for (index, width) in TEXT_PROPS_FIELDS.into_iter().enumerate() {
        if width != 0 && new_mask & (1 << index) != 0 {
            body.resize(body.len().next_multiple_of(width), 0);
            body.extend(&fields[index].to_le_bytes()[..width]);
        }
    }
    body.resize(body.len().next_multiple_of(4), 0);
    body.extend(name);
    body.extend(&text.bytes[text.cursor..]);
    let record = persisted_record(0x0200, &body)?;
    let mut edited = bytes.to_vec();
    edited.splice(range, record);
    Ok(edited)
}

fn read_control_text_alignment(bytes: &[u8], class: u16) -> Result<crate::vba_host::FormTextAlign, String> {
    use crate::vba_host::FormTextAlign;

    let (_, mut text) = control_text_props(bytes, class)?;
    let (_, fields) = text.fields(&TEXT_PROPS_FIELDS)?;
    // PARAFORMAT_Alignment and the VBA fmTextAlign enumeration order differ.
    match fields[6] {
        0 | 1 => Ok(FormTextAlign::Left),
        2 => Ok(FormTextAlign::Right),
        3 => Ok(FormTextAlign::Center),
        _ => Err(invalid()),
    }
}

fn write_control_text_alignment(
    bytes: &[u8],
    class: u16,
    alignment: crate::vba_host::FormTextAlign,
) -> Result<Vec<u8>, String> {
    use crate::vba_host::FormTextAlign;

    let stored = match alignment {
        FormTextAlign::Left => 1,
        FormTextAlign::Center => 3,
        FormTextAlign::Right => 2,
    };
    let (range, mut text) = control_text_props(bytes, class)?;
    let mask = text.word(4)?;
    for (index, &width) in TEXT_PROPS_FIELDS[..6].iter().enumerate() {
        if width != 0 && mask & (1 << index) != 0 {
            text.word(width)?;
        }
    }

    if mask & PARAGRAPH_ALIGN != 0 {
        let offset = range.start + 4 + text.cursor;
        text.word(1)?;
        let mut edited = bytes.to_vec();
        edited[offset] = stored;
        return Ok(edited);
    }
    if alignment == FormTextAlign::Left {
        return Ok(bytes.to_vec());
    }
    if mask & !0xf7 != 0 {
        return Err("The UserForm contains unknown text properties".into());
    }
    let mut body = text.bytes[..text.cursor].to_vec();
    body[..4].copy_from_slice(&(mask | PARAGRAPH_ALIGN).to_le_bytes());
    body.push(stored);
    if mask & (1 << 7) != 0 {
        body.resize(body.len().next_multiple_of(2), 0);
        body.extend((text.word(2)? as u16).to_le_bytes());
    }
    text.align(4)?;
    body.resize(body.len().next_multiple_of(4), 0);
    body.extend(&text.bytes[text.cursor..]);

    let size = u16::try_from(body.len()).map_err(|_| invalid())?;
    let mut edited = bytes[..range.start + 2].to_vec();
    edited.extend(size.to_le_bytes());
    edited.extend(body);
    edited.extend(&bytes[range.end..]);
    Ok(edited)
}

fn read_morph_column_widths(bytes: &[u8], count: usize) -> Result<Vec<Option<f64>>, String> {
    if count > ListBox::MAX_SOURCE_COLUMNS {
        return Err("Too many UserForm list column widths".into());
    }
    let mut stream = Reader::new(bytes);
    let mut record = stream.record(0x0200)?;
    let mask = record.word(4)?;
    for bit in [27, 28] {
        if mask & (1 << bit) != 0 {
            stream.skip_picture()?;
        }
    }
    stream.record(0x0200)?; // TextProps precedes the column records.
    (0..count).map(|_| {
        let mut column = stream.record(0x0200)?;
        match column.word(4)? {
            0 => Ok(None),
            1 => {
                let width = column.word(4)? as i32;
                match width {
                    -1 => Ok(None),
                    0.. => Ok(Some(to_points(width as u32))),
                    _ => Err(invalid()),
                }
            }
            _ => Err(invalid()),
        }
    }).collect()
}

fn read_morph_control(
    record: &mut Reader<'_>,
    kind: ControlKind,
) -> Result<(ControlRendering, MorphSettings), String> {
    let (low, high, values) = read_morph_fields(record)?;
    // [MS-OSHARED] RefEdit is a TextBox with an always-present drop button.
    if kind == ControlKind::RefEdit && (low & (1 << 8) == 0 || values[18] != 2) {
        return Err("Invalid UserForm RefEdit properties".into());
    }
    let list = matches!(kind, ControlKind::ListBox | ControlKind::ComboBox { .. });
    let list_width = if list { to_points(values[10]) } else { 0. };
    let option_style = if list {
        match values[17] {
            0 => false,
            1 => true,
            _ => return Err("Invalid UserForm ListStyle value".into()),
        }
    } else {
        false
    };
    let bound_column = if list && low & (1 << 11) != 0 { values[11] as u16 as i16 } else { 1 };
    let column_count = if list && low & (1 << 13) != 0 { values[13] as u16 as i16 } else { 1 };
    let multi_selection = if kind == ControlKind::ListBox {
        values[21] as u8
    } else {
        0
    };
    let text_column = if list && low & (1 << 12) != 0 {
        values[12] as u16 as i16
    } else {
        -1
    };
    let max_columns = ListBox::MAX_SOURCE_COLUMNS as i16;
    if list && (!(0..=max_columns).contains(&bound_column)
        || !(-1..=max_columns).contains(&column_count)
        || !(-1..=max_columns).contains(&text_column)
        || values[21] > 2
        || values[21] != 0 && multi_selection == 0)
    {
        return Err("Invalid UserForm list column or selection properties".into());
    }
    let kind = if matches!(kind, ControlKind::ComboBox { .. }) {
        match values[6] {
            7 => ControlKind::ComboBox { editable: false },
            3 => ControlKind::ComboBox { editable: true },
            _ => return Err("Invalid ComboBox display style".into()),
        }
    } else {
        kind
    };
    let drop_down_rows = matches!(kind, ControlKind::ComboBox { .. }).then(|| {
        if low & (1 << 14) != 0 {
            values[14]
        } else {
            ListBox::DEFAULT_DROP_DOWN_ROWS
        }
    });
    let (width, height) = if low & (1 << 8) != 0 {
        (to_points(record.word(4)?), to_points(record.word(4)?))
    } else {
        (0., 0.)
    };
    let value = if low & (1 << 22) != 0 {
        record.string(values[22])?
    } else {
        String::new()
    };
    if multi_selection != 0 && !value.is_empty() {
        return Err("A multi-select ListBox must have an empty saved Value".into());
    }
    let caption = if low & (1 << 23) != 0 {
        record.string(values[23])?
    } else {
        String::new()
    };
    let group = if high & 1 != 0 {
        record.string(values[32])?
    } else {
        String::new()
    };
    let flags = if low & 1 == 0 { MORPH_DEFAULT_FLAGS } else { values[0] };
    let editing = if kind.has_text_settings() {
        let text_box = kind == ControlKind::TextBox;
        TextEditing {
            caption_wrap: text_box.then_some(flags & MORPH_WORD_WRAP != 0),
            multiline: text_box && flags & MORPH_MULTI_LINE != 0,
            password_char: if text_box && low & (1 << 9) != 0 { values[9] as u16 } else { 0 },
            enter_key_behavior: text_box && flags & MORPH_ENTER_KEY != 0,
            recall_selection: flags & MORPH_ENTER_FIELD != 0,
            tab_key_behavior: text_box && flags & MORPH_TAB_KEY != 0,
            auto_tab: flags & MORPH_AUTO_TAB != 0,
            locked: values[0] & (1 << 2) != 0,
            match_required: matches!(kind, ControlKind::ComboBox { .. })
                && values[0] & (1 << 12) != 0,
            max_length: i32::try_from(values[3]).map_err(|_| invalid())?,
            ..TextEditing::default()
        }
    } else if kind.toggles() || kind == ControlKind::ListBox {
        TextEditing {
            locked: flags & (1 << 2) != 0,
            picture_position: if low & (1 << 24) != 0 { picture_position(values[24]) } else { None },
            accelerator: if kind.toggles() { values[MORPH_ACCELERATOR] as u16 } else { 0 },
            ..TextEditing::default()
        }
    } else {
        TextEditing::default()
    };
    Ok((
        (
            kind,
            caption,
            value,
            width,
            height,
            low & 1 == 0 || values[0] & 2 != 0,
            group,
        ),
        MorphSettings {
            editing,
            bound_column,
            column_count,
            column_width_count: if list { values[15] as usize } else { 0 },
            text_column,
            drop_down_rows,
            list_width,
            option_style,
            column_heads: list && flags & MORPH_COLUMN_HEADS != 0,
            match_entry: if list && low & (1 << 16) != 0 {
                MatchEntry::from_code(values[16]).ok_or("Invalid UserForm MatchEntry value")?
            } else {
                MatchEntry::default()
            },
            multi_selection,
        },
    ))
}

// MS-OFORMS 2.5.64.1 stores a pair of alignment points, not the
// ordinal exposed through the MSForms PicturePosition property.
const PICTURE_POSITIONS: [u32; 13] = [
        0x00020000, 0x00050003, 0x00080006, 0x00000002, 0x00030005, 0x00060008,
        0x00060000, 0x00070001, 0x00080002, 0x00000006, 0x00010007, 0x00020008,
        0x00040004,
];

fn picture_position(raw: u32) -> Option<u8> {
    PICTURE_POSITIONS.iter().position(|&value| value == raw).map(|index| index as u8)
}

fn caption_picture_field(class: u16) -> Option<(&'static [usize], usize)> {
    match class {
        17 => Some((&COMMAND_FIELDS, 7)),
        21 => Some((&LABEL_FIELDS, 10)),
        26..=28 => Some((&MORPH_FIELDS, 28)),
        _ => None,
    }
}

fn caption_picture(bytes: &[u8], class: u16, budget: u64) -> Result<Option<Box<crate::vba_host::FormPicture>>, String> {
    let mut stream = Reader::new(bytes);
    let mask = stream.record(0x0200)?.word(4)?;
    let Some((_, bit)) = caption_picture_field(class) else { return Ok(None) };
    if mask & (1 << bit) == 0 {
        return Ok(None);
    }
    if bit == 28 && mask & (1 << 27) != 0 {
        stream.skip_picture()?;
    }
    let mut picture = Box::<crate::vba_host::FormPicture>::default();
    picture.decode_data(stream.picture()?, budget, (96, 96))?;
    Ok(Some(picture))
}

fn read_caption_control<const N: usize>(
    record: &mut Reader<'_>,
    kind: ControlKind,
    fields: &[usize; N],
    accelerator_field: usize,
    editing: &mut TextEditing,
) -> Result<ControlRendering, String> {
    let (mask, data) = record.fields(fields)?;
    editing.accelerator = data[accelerator_field] as u16;
    if mask & (1 << 4) != 0 {
        editing.picture_position = picture_position(data[4]);
    }
    let caption = if mask & (1 << 3) != 0 {
        record.string(data[3])?
    } else {
        String::new()
    };
    let width = to_points(record.word(4)?);
    let height = to_points(record.word(4)?);
    Ok((
        kind,
        caption,
        String::new(),
        width,
        height,
        mask & 4 == 0 || data[2] & 2 != 0,
        String::new(),
    ))
}

#[cfg(test)]
mod tests {
    use super::{
        ControlKind, FormDesign, MatchEntry, NewControl, Reader, SiteBinding, read_morph_control,
        read_numeric_control,
    };
    use std::{
        io::{Cursor, Write},
        path::Path,
    };

    #[test]
    fn reads_forms_paragraph_alignment_without_modifying_other_text_properties() {
        use crate::vba_host::FormTextAlign;
        for (value, alignment) in [(1, FormTextAlign::Left), (2, FormTextAlign::Right), (3, FormTextAlign::Center)] {
            let mut stream = vec![0, 2, 4, 0, 0, 0, 0, 0];
            stream.extend([0, 2, 12, 0, 0b1110_0100, 0, 0, 0]); // TextProps with height, pitch, alignment and weight.
            stream.extend(200u32.to_le_bytes());
            stream.extend([17, value]);
            stream.extend(700u16.to_le_bytes());
            for class in [21, 23, 25] {
                assert_eq!(super::read_control_text_alignment(&stream, class), Ok(alignment));
            }
        }
    }

    #[test]
    fn distinguishes_userform_refedit_clsid_from_event_interface_id() {
        let other = [7; 16];
        let class = |clsid, interface| {
            let mut data = (1u32 | 2 | 16 | 64).to_le_bytes().to_vec();
            data.extend([0; 8]);
            data.extend(clsid);
            data.extend(interface);
            data
        };
        let matching = class(super::REFEDIT_CLSID, other);
        assert_eq!(
            super::read_site_class_id(Reader::new(&matching)),
            Some(super::REFEDIT_CLSID)
        );
        let matching_interface = class(other, super::REFEDIT_CLSID);
        assert_eq!(
            super::read_site_class_id(Reader::new(&matching_interface)),
            Some(other)
        );
        assert_eq!(
            super::read_site_class_id(Reader::new(&matching[..20])),
            None
        );
    }

    #[test]
    fn loads_single_column_userform_row_source_from_workbook_cells() {
        use super::super::{inspect_project, writer};
        use crate::vba_host::{WorkbookMacro, run_workbook_macro};
        use ibis_doc_model::Document;
        use ibis_formats::{Kind, blank_file, open};

        let mut document = Document::new(
            open(blank_file(Kind::Workbook).unwrap())
                .unwrap()
                .presentation,
        );
        let sheet = document.presentation().slides[0].id;
        run_workbook_macro(
            &mut document,
            sheet,
            "Sub Setup()\nRange(\"A1\").Value = \"first\"\nRange(\"A3\").Value = 42\nNames.Add Name:=\"ListRows\", RefersTo:=\"=Sheet1!$A$1:$A$3\"\nEnd Sub",
            "Setup",
            &[],
        )
        .unwrap();

        let project = writer::create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[])
            .and_then(writer::append_blank_form)
            .unwrap();
        let base = inspect_project(project)
            .unwrap()
            .into_iter()
            .find(|module| module.name == "UserForm1")
            .unwrap()
            .design
            .unwrap()
            .unwrap();
        let (with_list, objects) = base.append_control(&[], NewControl::ListBox).unwrap();
        let design = FormDesign::read(with_list).unwrap();
        let (with_combo, objects) = design
            .append_control(&objects, NewControl::ComboBox)
            .unwrap();
        let design = FormDesign::read(with_combo).unwrap();
        let set_source = |design: FormDesign, index: usize, field, value| {
            let site = &design.sites[index];
            let replacement =
                super::set_site_string(&design.bytes[site.record.clone()], field, value).unwrap();
            FormDesign::read(design.replace_site_record(site, &replacement).unwrap()).unwrap()
        };
        let list = super::ControlTarget::Root("ListBox1".into());
        let combo = super::ControlTarget::Root("ComboBox1".into());
        let edited = design
            .edit_site_source(&list, SiteBinding::RowSource, "Sheet1!$A$1:$A$3")
            .unwrap();
        let design = FormDesign::read(edited.design).unwrap();
        let untouched_list = design.bytes[design.sites[0].record.clone()].to_vec();
        let edited = design
            .edit_site_source(&combo, SiteBinding::RowSource, "ListRows")
            .unwrap();
        let design = FormDesign::read(edited.design).unwrap();
        assert_eq!(design.bytes[design.sites[0].record.clone()], untouched_list);
        assert_eq!(
            design.site_source(1),
            Some((SiteBinding::RowSource, "ListRows"))
        );
        let mut form = design
            .instantiate_for_workbook("UserForm1", &objects, document.presentation(), sheet)
            .unwrap();
        for control in &form.controls {
            let list = control.list.as_ref().unwrap();
            assert_eq!([list.row_cell(0, 0), list.row_cell(1, 0), list.row_cell(2, 0)], ["first", "", "42"]);
            assert_eq!(list.selected, None);
        }
        let mut runner = WorkbookMacro::load(
            r#"
Sub ColumnHeadings()
    Range("F1:G1").Value2 = Array("Department", "Code")
    Range("F2:G2").Value2 = Array("Sales", "SD")
    ListBox1.ColumnCount = 2
    ListBox1.RowSource = "F2:G2"
    Debug.Print ListBox1.ColumnHeads
    ListBox1.ColumnHeads = True
    ComboBox1.ColumnHeads = True
    ComboBox1.ColumnCount = 2
    ComboBox1.RowSource = "F2:G2"
    Debug.Print ListBox1.ColumnHeads, ComboBox1.ColumnHeads
    Debug.Print ListBox1.ListCount, ComboBox1.ListCount
    Debug.Print ListBox1.List(0, 0), ComboBox1.List(0, 1)
End Sub

Sub RebindLists()
    Range("D1").Value = "new first"
    Range("D2").Value = "replacement"
    Names.Add Name:="NewRows", RefersTo:="=Sheet1!$D$1:$D$2"
    ListBox1.ListIndex = 2
    ListBox1.RowSource = "Sheet1!$A$1:$A$3"
    Debug.Print ListBox1.ListIndex
    ListBox1.RowSource = "NewRows"
    Debug.Print ListBox1.ListIndex
    Debug.Print ListBox1.List(0)
    ComboBox1.Text = "replacement"
    ComboBox1.RowSource = "D1:D2"
    Debug.Print ComboBox1.ListIndex
    Debug.Print ComboBox1.Value
    On Error Resume Next
    ListBox1.RowSource = "[Other.xlsm]Sheet1!A1:A2"
    Debug.Print Err.Number
    Err.Clear
    ComboBox1.RowSource = "A:B"
    Debug.Print Err.Number
    Err.Clear
    ListBox1.AddItem "blocked"
    Debug.Print Err.Number
    On Error GoTo 0
    Debug.Print ListBox1.RowSource
    Debug.Print ComboBox1.RowSource
    ListBox1.ListIndex = 1
    Range("D1").Value = "refreshed"
    Range("D2").Value = "updated selection"
    Worksheets.Add.Name = "OtherData"
    Range("D1").Value = "other worksheet"
    Debug.Print ListBox1.List(0)
    Debug.Print ListBox1.ListIndex, ListBox1.Value
    Debug.Print ComboBox1.List(0)
    Worksheets("Sheet1").Activate
    Range("D2").Value = "replacement"
    ListBox1.RowSource = ""
    ComboBox1.RowSource = ""
    Debug.Print ListBox1.ListCount
    Debug.Print ComboBox1.ListCount
    ListBox1.AddItem "custom"
    ComboBox1.AddItem "manual"
    ListBox1.RowSource = ""
    Debug.Print ListBox1.List(0)
    Debug.Print ComboBox1.List(0)
End Sub

Sub CopyListArrays()
    Dim source(3 To 5, -2 To -2) As Variant
    Dim lists As Variant
    Dim columns As Variant
    Dim invalid(0 To 1, 0 To 10) As Variant
    Dim bad(0 To 1, 0 To 0) As Variant
    source(3, -2) = "alpha"
    source(4, -2) = 42
    source(5, -2) = True
    ListBox1.List = source
    lists = ListBox1.List
    columns = ListBox1.Column
    Debug.Print LBound(lists, 1), UBound(lists, 1), LBound(lists, 2), UBound(lists, 2)
    Debug.Print LBound(columns, 1), UBound(columns, 1), LBound(columns, 2), UBound(columns, 2)
    Debug.Print lists(0, 0), lists(1, 0), columns(0, 2)
    ComboBox1.Column = columns
    Debug.Print IsNull(ComboBox1.Column(0))
    ComboBox1.ListIndex = 1
    Debug.Print ComboBox1.Column(0)
    ComboBox1.Column(0) = "changed"
    Debug.Print ComboBox1.List(1, 0), ComboBox1.Column(0, 2)
    On Error Resume Next
    ListBox1.List = invalid
    Debug.Print Err.Number
    Err.Clear
    bad(0, 0) = "must not appear"
    bad(1, 0) = Null
    ListBox1.List = bad
    Debug.Print Err.Number
    Err.Clear
    ComboBox1.RowSource = "D1:D2"
    ComboBox1.Column = columns
    Debug.Print Err.Number
    On Error GoTo 0
    Debug.Print ListBox1.List(0, 0), ComboBox1.List(1, 0)
End Sub

Sub CopySingleColumn()
    Dim vector(-3 To -1) As String
    vector(-3) = "one"
    vector(-2) = "two"
    vector(-1) = "three"
    ComboBox1.RowSource = ""
    ComboBox1.Column = vector
    Debug.Print ComboBox1.ListCount
    Debug.Print ComboBox1.Column(Row:=2)
    ComboBox1.Column(Row:=1, Column:=0) = "second"
    ComboBox1.ListIndex = 1
    Debug.Print ComboBox1.Column(Column:=0)
    Debug.Print ComboBox1.Column(Row:=0, Column:=0)
    On Error Resume Next
    ListBox1.List = vector
    Debug.Print Err.Number
    On Error GoTo 0
    Debug.Print ListBox1.List(0, 0)
    ComboBox1.Column = Array()
    Debug.Print ComboBox1.ListCount
End Sub

Sub BoundIndex()
    Debug.Print ListBox1.BoundColumn
    Debug.Print ListBox1.Value
    Debug.Print ListBox1.Text
    ListBox1.Value = 0
    Debug.Print ListBox1.ListIndex
    Debug.Print ListBox1.Text
    ListBox1.BoundColumn = 1
    Debug.Print ListBox1.Value
    ComboBox1.BoundColumn = 0
    ComboBox1.Value = 2
    Debug.Print ComboBox1.Value
    Debug.Print ComboBox1.Text
    ComboBox1.Value = -1
    Debug.Print ComboBox1.Value
    On Error Resume Next
    ComboBox1.BoundColumn = 2
    Debug.Print Err.Number
    Err.Clear
    ComboBox1.Value = 3
    Debug.Print Err.Number
    On Error GoTo 0
    Debug.Print ComboBox1.BoundColumn
End Sub

Sub ProjectTextColumn()
    Debug.Print ListBox1.TextColumn
    Debug.Print ListBox1.Text
    Debug.Print ListBox1.Value
    ListBox1.Text = "0"
    Debug.Print ListBox1.ListIndex
    Debug.Print ListBox1.Text
    ComboBox1.TextColumn = 0
    ComboBox1.Value = "first"
    Debug.Print ComboBox1.Text
    Debug.Print ComboBox1.TextLength
    ComboBox1.Text = "2"
    Debug.Print ComboBox1.ListIndex
    Debug.Print ComboBox1.Value
    ComboBox1.TextColumn = -1
    Debug.Print ComboBox1.Text
    ComboBox1.TextColumn = 1
    Debug.Print ComboBox1.TextLength
    On Error Resume Next
    ComboBox1.TextColumn = -2
    Debug.Print Err.Number
    On Error GoTo 0
    Debug.Print ComboBox1.TextColumn
End Sub

Sub DropDownRows()
    Debug.Print ComboBox1.ListRows
    Debug.Print VarType(ComboBox1.ListRows)
    ComboBox1.ListRows = 3
    Debug.Print ComboBox1.ListRows
    ComboBox1.ListRows = 0
    Debug.Print ComboBox1.ListRows
    On Error Resume Next
    ComboBox1.ListRows = -1
    Debug.Print Err.Number
    Err.Clear
    Debug.Print ListBox1.ListRows
    Debug.Print Err.Number
    On Error GoTo 0
    Debug.Print ComboBox1.ListRows
    Debug.Print ComboBox1.ListCount
End Sub

Sub SetListWidth()
    Debug.Print ComboBox1.ListWidth
    ComboBox1.ListWidth = 120.5
    Debug.Print ComboBox1.ListWidth
    ComboBox1.ListWidth = "90 pt"
    Debug.Print ComboBox1.ListWidth
    On Error Resume Next
    ComboBox1.ListWidth = -1
    Debug.Print Err.Number
    On Error GoTo 0
    Debug.Print ComboBox1.ListWidth
End Sub

Sub ResetListWidth()
    ComboBox1.ListWidth = 0
    Debug.Print ComboBox1.ListWidth
End Sub

Sub SetListStyle()
    Dim style As MSForms.fmListStyle
    style = MSForms.fmListStyleOption
    Debug.Print ListBox1.ListStyle
    ListBox1.ListIndex = 2
    ListBox1.ListStyle = style
    Debug.Print ListBox1.ListStyle
    Debug.Print ListBox1.Selected(2)
    ComboBox1.ListStyle = fmListStyleOption
    Debug.Print ComboBox1.ListStyle
    On Error Resume Next
    ComboBox1.ListStyle = 2
    Debug.Print Err.Number
    On Error GoTo 0
    Debug.Print ComboBox1.ListStyle
    ComboBox1.ListStyle = fmListStylePlain
    Debug.Print ComboBox1.ListStyle
End Sub

Sub SetMultiSelect()
    Dim mode As MSForms.fmMultiSelect
    mode = MSForms.fmMultiSelectMulti
    ListBox1.RowSource = ""
    ListBox1.AddItem "Alfa"
    ListBox1.AddItem "Bravo"
    ListBox1.AddItem "Charlie"
    ListBox1.MultiSelect = mode
    ListBox1.Selected(0) = True
    ListBox1.Selected(2) = True
    ListBox1.ListIndex = 1
    Debug.Print IsNull(ListBox1.Value)
    Debug.Print ListBox1.ListIndex
    Debug.Print ListBox1.Selected(0)
    Debug.Print ListBox1.Selected(1)
    Debug.Print ListBox1.Selected(2)
    ListBox1.Selected(20) = True
    ListBox1.AddItem "New", 1
    Debug.Print ListBox1.Selected(3)
    ListBox1.RemoveItem 0
    Debug.Print ListBox1.Selected(2)
    Debug.Print ListBox1.ListIndex
    On Error Resume Next
    ListBox1.Value = "wrong"
    Debug.Print Err.Number
    Err.Clear
    ListBox1.MultiSelect = 3
    Debug.Print Err.Number
    On Error GoTo 0
    ListBox1.MultiSelect = fmMultiSelectSingle
    Debug.Print ListBox1.ListIndex
    Debug.Print ListBox1.Value
    ListBox1.BoundColumn = 1
    Debug.Print ListBox1.Value
End Sub
"#,
        )
        .unwrap();
        let rebound = runner
            .invoke_form(&mut document, sheet, "RebindLists", &mut form, &mut true)
            .unwrap();
        assert_eq!(
            rebound.immediate_output,
            [
                "2",
                "-1",
                "new first",
                "1",
                "replacement",
                "380",
                "380",
                "70",
                "NewRows",
                "D1:D2",
                "refreshed",
                "1\tupdated selection",
                "refreshed",
                "0",
                "0",
                "custom",
                "manual",
            ]
        );
        let arrays = runner
            .invoke_form(&mut document, sheet, "CopyListArrays", &mut form, &mut true)
            .unwrap();
        let output = arrays
            .immediate_output
            .iter()
            .flat_map(|line| line.split_whitespace())
            .collect::<Vec<_>>();
        assert_eq!(
            output,
            [
                "0",
                "2",
                "0",
                "0",
                "0",
                "0",
                "0",
                "2",
                "alpha",
                "42",
                "True",
                "True",
                "42",
                "changed",
                "True",
                "380",
                "94",
                "70",
                "alpha",
                "replacement",
            ]
        );
        let vector = runner
            .invoke_form(
                &mut document,
                sheet,
                "CopySingleColumn",
                &mut form,
                &mut true,
            )
            .unwrap();
        assert_eq!(
            vector.immediate_output,
            ["3", "three", "second", "one", "13", "alpha", "0"]
        );
        let list_layout = |bound_column, text_column, value: u8| {
            let mut body = ((1u64 << 6) | (1 << 8) | (1 << 11) | (1 << 12) | (1 << 22))
                .to_le_bytes()
                .to_vec();
            body.extend([2, 0]); // fmDisplayStyleList and alignment before BoundColumn.
            body.extend(u16::to_le_bytes(bound_column));
            body.extend(i16::to_le_bytes(text_column));
            body.extend([0, 0]); // Align the Value length.
            body.extend(0x8000_0001u32.to_le_bytes());
            body.extend(super::encode_size(72., 54.).unwrap());
            body.extend([value, 0, 0, 0]);
            design
                .edit_target_object(&objects, &list, |_, _| {
                    super::persisted_record(0x0200, &body)
                })
                .unwrap()
        };
        for (column, text_column, value) in [(2, -1, b'2'), (0, -1, b'9'), (0, -2, b'2')] {
            let invalid = list_layout(column, text_column, value);
            assert!(
                FormDesign::read(invalid.design)
                    .unwrap()
                    .instantiate_for_workbook(
                        "UserForm1",
                        &invalid.objects,
                        document.presentation(),
                        sheet,
                    )
                    .is_err()
            );
        }
        let bound = list_layout(0, -1, b'2');
        let mut indexed = FormDesign::read(bound.design)
            .unwrap()
            .instantiate_for_workbook("UserForm1", &bound.objects, document.presentation(), sheet)
            .unwrap();
        let mut with_headings = form.clone();
        let result = runner.invoke_form(
            &mut document, sheet, "ColumnHeadings", &mut with_headings, &mut true,
        ).unwrap();
        assert_eq!(result.immediate_output, ["False", "True\tTrue", "1\t1", "Sales\tSD"]);
        for control in &with_headings.controls {
            let list = control.list.as_ref().unwrap();
            assert_eq!(list.visible_headers().unwrap(), ["Department", "Code"]);
            assert_eq!(list.selected, None);
        }

        let result = runner
            .invoke_form(&mut document, sheet, "BoundIndex", &mut indexed, &mut true)
            .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "0", "2", "42", "0", "first", "first", "2", "42", "-1", "380", "380", "0"
            ]
        );
        let projected = list_layout(0, 0, b'2');
        let mut text_projected = FormDesign::read(projected.design)
            .unwrap()
            .instantiate_for_workbook(
                "UserForm1",
                &projected.objects,
                document.presentation(),
                sheet,
            )
            .unwrap();
        let projected = runner
            .invoke_form(
                &mut document,
                sheet,
                "ProjectTextColumn",
                &mut text_projected,
                &mut true,
            )
            .unwrap();
        assert_eq!(
            projected.immediate_output,
            [
                "0", "2", "2", "0", "0", "0", "1", "2", "42", "42", "2", "380", "1"
            ]
        );
        let rows = runner
            .invoke_form(
                &mut document,
                sheet,
                "DropDownRows",
                &mut text_projected,
                &mut true,
            )
            .unwrap();
        assert_eq!(
            rows.immediate_output,
            ["8", "3", "3", "0", "380", "438", "0", "3"]
        );
        assert_eq!(
            text_projected.controls[1]
                .list
                .as_ref()
                .unwrap()
                .drop_down_rows(),
            0
        );
        let combo_list = |form: &crate::vba_host::RuntimeForm| {
            form.controls[1]
                .list
                .as_ref()
                .unwrap()
                .drop_down_width(100., 20.)
        };
        assert_eq!(combo_list(&text_projected), 80.);
        let resized = runner
            .invoke_form(
                &mut document,
                sheet,
                "SetListWidth",
                &mut text_projected,
                &mut true,
            )
            .unwrap();
        assert_eq!(resized.immediate_output, ["0", "120.5", "90", "380", "90"]);
        assert_eq!(combo_list(&text_projected), 90.);
        let reset = runner
            .invoke_form(
                &mut document,
                sheet,
                "ResetListWidth",
                &mut text_projected,
                &mut true,
            )
            .unwrap();
        assert_eq!(reset.immediate_output, ["0"]);
        assert_eq!(combo_list(&text_projected), 100.);
        let styled = runner
            .invoke_form(
                &mut document,
                sheet,
                "SetListStyle",
                &mut text_projected,
                &mut true,
            )
            .unwrap();
        assert_eq!(
            styled.immediate_output,
            ["0", "1", "True", "1", "380", "1", "0"]
        );
        assert!(
            text_projected.controls[0]
                .list
                .as_ref()
                .unwrap()
                .show_option_buttons()
        );
        assert!(
            !text_projected.controls[1]
                .list
                .as_ref()
                .unwrap()
                .show_option_buttons()
        );
        let multiple = runner
            .invoke_form(
                &mut document,
                sheet,
                "SetMultiSelect",
                &mut text_projected,
                &mut true,
            )
            .unwrap();
        assert_eq!(
            multiple.immediate_output,
            [
                "True", "1", "True", "False", "True", "True", "True", "1", "380", "380", "2", "2",
                "Charlie"
            ]
        );
        // A rectangular two-column RowSource is supported.
        assert!(SiteBinding::RowSource.validate(document.presentation(), sheet, "A1:B2").is_ok());
        for unsupported in [
            "A1:A4097",
            "A:A",
            "A1,A3",
            "MISSING",
            "OFFSET(A1,0,0,3)",
            "[Book.xlsx]Sheet1!A1:A3",
        ] {
            assert!(
                SiteBinding::RowSource
                    .validate(document.presentation(), sheet, unsupported)
                    .is_err()
            );
            let design = set_source(
                FormDesign::read(design.bytes.clone()).unwrap(),
                1,
                14,
                unsupported,
            );
            let result = design.instantiate_for_workbook(
                "UserForm1",
                &objects,
                document.presentation(),
                sheet,
            );
            assert!(
                result.err().unwrap().contains("ComboBox1.RowSource"),
                "{unsupported}"
            );
        }
        let result = design
            .edit_site_source(&combo, SiteBinding::RowSource, "")
            .unwrap();
        let cleared = FormDesign::read(result.design).unwrap();
        assert_eq!(cleared.site_source(1), Some((SiteBinding::RowSource, "")));
        let model = cleared
            .instantiate_for_workbook("UserForm1", &objects, document.presentation(), sheet)
            .unwrap();
        assert!(model.controls[1].list.as_ref().unwrap().items.is_empty());
        let design = set_source(design, 1, 13, "A1");
        assert!(
            design
                .instantiate_for_workbook("UserForm1", &objects, document.presentation(), sheet)
                .err()
                .unwrap()
                .contains("ComboBox1.ControlSource")
        );
    }

    #[test]
    fn reads_and_writes_a_textbox_control_source_in_the_workbook_transaction() {
        use super::super::{inspect_project, writer};
        use crate::vba_host::{
            WorkbookEventRuntime, WorkbookExecution, WorkbookMacro, run_workbook_macro,
        };
        use ibis_doc_model::{CellValue, Document, sheet_calc::sheet_of_slide};
        use ibis_formats::{Kind, blank_file, open};
        use std::collections::BTreeMap;

        let mut document = Document::new(
            open(blank_file(Kind::Workbook).unwrap())
                .unwrap()
                .presentation,
        );
        let sheet = document.presentation().slides[0].id;
        run_workbook_macro(&mut document, sheet, "Sub Setup()\nRange(\"A1\").Value = \"initial\"\nNames.Add Name:=\"TextCell\", RefersTo:=\"=Sheet1!$A$1\"\nEnd Sub", "Setup", &[]).unwrap();
        let project = writer::create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[])
            .and_then(writer::append_blank_form)
            .unwrap();
        let base = inspect_project(project)
            .unwrap()
            .into_iter()
            .find(|module| module.name == "UserForm1")
            .unwrap()
            .design
            .unwrap()
            .unwrap();
        let (design, objects) = base.append_control(&[], NewControl::TextBox).unwrap();
        let design = FormDesign::read(design).unwrap();
        let load = |document: &Document, source| {
            let site = &design.sites[0];
            let replacement =
                super::set_site_string(&design.bytes[site.record.clone()], 13, source).unwrap();
            FormDesign::read(design.replace_site_record(site, &replacement).unwrap())
                .unwrap()
                .instantiate_for_workbook("UserForm1", &objects, document.presentation(), sheet)
        };
        for source in ["Sheet1!$A$1", "TextCell"] {
            let form = load(&document, source).unwrap();
            assert_eq!(form.controls[0].value, "initial");
        }
        for source in [
            "A1:B1",
            "A:A",
            "[External.xlsx]Sheet1!A1",
            "OFFSET(A1,0,0)",
            "MissingName",
        ] {
            let err = load(&document, source).err().unwrap();
            assert!(err.contains("TextBox1.ControlSource"), "{err}");
        }
        let mut form = load(&document, "TextCell").unwrap();
        let mut runner = WorkbookMacro::load(
            r#"
Sub AssignScalars()
    TextBox1.Value = 37
    Debug.Print TypeName(TextBox1.Value), Range("A1").Value2
    TextBox1.Text = True
    Debug.Print TypeName(TextBox1.Text), TextBox1.Text
    TextBox1.Value = Null
    Debug.Print IsEmpty(Range("A1").Value2)
End Sub

Sub Run()
    Debug.Print TextBox1.ControlSource
    Debug.Print TextBox1.Value
    TextBox1.Text = "=1+2"
    Debug.Print Range("A1").Value2
    Range("A1").Value = "from cell"
    Debug.Print TextBox1.Text
End Sub

Sub TextBox1_Change()
    Range("B1").Value = "change:" & TextBox1.Text
End Sub

Sub Rebind()
    Range("D1").Value = "next cell"
    Names.Add Name:="NewTextCell", RefersTo:="=Sheet1!$D$1"
    TextBox1.ControlSource = "NewTextCell"
    Debug.Print TextBox1.ControlSource
    Debug.Print TextBox1.Text
    Debug.Print Range("D1").Value2
    On Error Resume Next
    TextBox1.ControlSource = "[Other.xlsx]Sheet1!A1"
    Debug.Print Err.Number
    Err.Clear
    TextBox1.ControlSource = "D1:E1"
    Debug.Print Err.Number
    On Error GoTo 0
    Debug.Print TextBox1.ControlSource
    TextBox1.Value = "new bound value"
    TextBox1.ControlSource = ""
    Debug.Print Len(TextBox1.ControlSource)
    Debug.Print TextBox1.Text
    TextBox1.Value = "unbound text"
    Debug.Print Range("D1").Value2
    Debug.Print Range("A1").Value2
End Sub
"#,
        )
        .unwrap();
        let mut scratch = Document::new(document.presentation().clone());
        let scalar = runner
            .invoke_form(&mut scratch, sheet, "AssignScalars", &mut form.clone(), &mut true)
            .unwrap();
        assert_eq!(scalar.immediate_output, ["String\t37", "String\tTrue", "True"]);

        let result = runner
            .invoke_form(&mut document, sheet, "Run", &mut form, &mut true)
            .unwrap();
        assert_eq!(
            result.immediate_output,
            ["TextCell", "initial", "=1+2", "from cell"]
        );
        assert_eq!(form.controls[0].value, "from cell");

        let mut runtime = WorkbookEventRuntime::for_runner(&runner);
        let mut sheets = BTreeMap::new();
        sheets.insert(
            sheet,
            WorkbookMacro::load(
                r#"
Private Sub Worksheet_Change(ByVal Target As Range)
    If Target.Address = "$A$1" Then Range("C1").Value = Target.Value2
End Sub
"#,
            )
            .unwrap(),
        );
        runtime
            .dispatch(
                &mut document,
                sheet,
                WorkbookExecution::BoundControl {
                    runner: &mut runner,
                    form: &mut form,
                    index: 0,
                    input: crate::vba_host::BoundFormInput::Text("user input".into()),
                },
                &mut sheets,
                None,
                &mut true,
            )
            .unwrap();
        let value = |document: &Document, column| {
            document
                .presentation()
                .slide(sheet)
                .and_then(sheet_of_slide)
                .unwrap()
                .cell(0, column)
                .map(|cell| cell.value.clone())
                .unwrap_or(CellValue::Empty)
        };
        for column in [0, 2] {
            assert_eq!(
                value(&document, column),
                CellValue::Text("user input".into())
            );
        }
        assert_eq!(
            value(&document, 1),
            CellValue::Text("change:user input".into())
        );
        assert!(document.undo());
        assert_eq!(value(&document, 0), CellValue::Text("from cell".into()));
        assert_eq!(value(&document, 1), CellValue::Text("change:=1+2".into()));
        assert_eq!(value(&document, 2), CellValue::Empty);

        let rebound = runner
            .invoke_form(&mut document, sheet, "Rebind", &mut form, &mut true)
            .unwrap();
        assert_eq!(
            rebound.immediate_output,
            [
                "NewTextCell",
                "next cell",
                "next cell",
                "380",
                "380",
                "NewTextCell",
                "0",
                "new bound value",
                "new bound value",
                "from cell",
            ]
        );
        assert!(form.controls[0].editing.source.is_none());
        assert_eq!(form.controls[0].value, "unbound text");
        assert_eq!(
            value(&document, 3),
            CellValue::Text("new bound value".into())
        );
        assert_eq!(value(&document, 0), CellValue::Text("from cell".into()));
    }

    #[test]
    fn vba_numeric_control_sources_preserve_cell_types_and_event_order() {
        use crate::vba_host::{BoundFormInput, WorkbookEventRuntime, WorkbookExecution, WorkbookMacro};
        use ibis_doc_model::{CellValue, Document, sheet_calc::worksheet_by_id};

        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let project = super::super::writer::create_workbook_project(
            "Sub Main()\nEnd Sub", "ThisWorkbook", &[],
        ).and_then(super::super::writer::append_blank_form).unwrap();
        let mut design = super::super::inspect_project(project).unwrap().into_iter()
            .find(|module| module.name == "UserForm1").unwrap().design.unwrap().unwrap();
        let mut objects = Vec::new();
        for (index, (kind, cell)) in [(NewControl::SpinButton, "B1"), (NewControl::ScrollBar, "C1")].into_iter().enumerate() {
            let (updated, new_objects) = design.append_control(&objects, kind).unwrap();
            objects = new_objects;
            design = FormDesign::read(updated).unwrap();
            let site = &design.sites[index];
            let replacement = super::set_site_string(&design.bytes[site.record.clone()], 13, cell).unwrap();
            design = FormDesign::read(design.replace_site_record(site, &replacement).unwrap()).unwrap();
            assert_eq!(design.site_source(index), Some((SiteBinding::ControlSource, cell)));
        }
        let mut form = design.instantiate_for_workbook(
            "UserForm1", &objects, document.presentation(), worksheet,
        ).unwrap();
        let source = r#"
Sub Run()
    SpinButton1.Value = 5
    ScrollBar1.Value = 8
    Debug.Print Range("B1").Value2, Range("C1").Value2, TypeName(SpinButton1.Value)
    On Error Resume Next
    SpinButton1.Value = SpinButton1.Max + 1
    Debug.Print Err.Number, Range("B1").Value2
    Err.Clear
    ScrollBar1.ControlSource = "B1:C1"
    Debug.Print Err.Number, ScrollBar1.ControlSource
End Sub
Private Sub SpinButton1_Change()
    Debug.Print "change", SpinButton1.Value
End Sub
Private Sub SpinButton1_SpinUp()
    Debug.Print "up", SpinButton1.Value
End Sub
Private Sub ScrollBar1_Scroll()
    Debug.Print "scroll", ScrollBar1.Value
End Sub
"#;
        let mut runner = WorkbookMacro::load(source).unwrap();
        let output = runner.invoke_form(&mut document, worksheet, "Run", &mut form, &mut true).unwrap();
        assert_eq!(output.immediate_output, ["change\t5", "5\t8\tLong", "380\t5", "380\tC1"]);
        let mut runtime = WorkbookEventRuntime::for_runner(&runner);
        for (index, input, expected) in [
            (0, BoundFormInput::Numeric(6, Some("SpinUp")), vec!["change\t6", "up\t6"]),
            (1, BoundFormInput::Numeric(9, Some("Scroll")), vec!["scroll\t9"]),
        ] {
            let result = runtime.dispatch(
                &mut document, worksheet,
                WorkbookExecution::BoundControl { runner: &mut runner, form: &mut form, index, input },
                &mut Default::default(), None, &mut true,
            ).unwrap();
            assert_eq!(result.immediate_output, expected);
        }
        let data = worksheet_by_id(document.presentation(), worksheet).unwrap();
        assert_eq!(data.cell(0, 1).unwrap().value, CellValue::Number(6.));
        assert_eq!(data.cell(0, 2).unwrap().value, CellValue::Number(9.));
    }

    #[test]
    fn vba_binds_checkbox_and_toggle_button_values_to_boolean_cells() {
        use crate::vba_host::{BoundFormInput, WorkbookEventRuntime, WorkbookExecution, WorkbookMacro};
        use ibis_doc_model::{CellValue, Document, sheet_calc::worksheet_by_id};

        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let worksheet = document.presentation().slides[0].id;
        let project = super::super::writer::create_workbook_project(
            "Sub Main()\nEnd Sub", "ThisWorkbook", &[],
        ).and_then(super::super::writer::append_blank_form).unwrap();
        let mut design = super::super::inspect_project(project).unwrap().into_iter()
            .find(|module| module.name == "UserForm1").unwrap().design.unwrap().unwrap();
        let mut objects = Vec::new();
        for (index, (kind, cell)) in [(NewControl::CheckBox, "B1"), (NewControl::ToggleButton, "C1")].into_iter().enumerate() {
            let (updated, new_objects) = design.append_control(&objects, kind).unwrap();
            objects = new_objects;
            design = FormDesign::read(updated).unwrap();
            let site = &design.sites[index];
            let replacement = super::set_site_string(&design.bytes[site.record.clone()], 13, cell).unwrap();
            design = FormDesign::read(design.replace_site_record(site, &replacement).unwrap()).unwrap();
            assert_eq!(design.site_source(index), Some((SiteBinding::ControlSource, cell)));
        }
        let mut form = design.instantiate_for_workbook(
            "UserForm1", &objects, document.presentation(), worksheet,
        ).unwrap();
        let source = r#"
Sub Run()
    CheckBox1.Locked = True
    CheckBox1.Value = True
    ToggleButton1.Value = True
    Debug.Print Range("B1").Value2, Range("C1").Value2
    ToggleButton1.TripleState = True
    ToggleButton1.Value = Null
    Debug.Print IsNull(ToggleButton1.Value), IsEmpty(Range("C1").Value2)
End Sub

Private Sub CheckBox1_Change()
    Debug.Print "change", CheckBox1.Value
End Sub
Private Sub CheckBox1_Click()
    Debug.Print "click", CheckBox1.Value
End Sub
"#;
        let mut runner = WorkbookMacro::load(source).unwrap();
        let output = runner.invoke_form(&mut document, worksheet, "Run", &mut form, &mut true).unwrap();
        assert_eq!(output.immediate_output, ["change\tTrue", "True\tTrue", "True\tTrue"]);
        let mut runtime = WorkbookEventRuntime::for_runner(&runner);
        assert!(form.controls[0].editing.locked);
        let blocked = runtime.dispatch(
            &mut document, worksheet,
            WorkbookExecution::BoundControl {
                runner: &mut runner, form: &mut form, index: 0,
                input: BoundFormInput::Toggle(Some(false)),
            },
            &mut Default::default(), None, &mut true,
        ).unwrap();
        assert!(blocked.immediate_output.is_empty());
        assert_eq!(worksheet_by_id(document.presentation(), worksheet).unwrap()
            .cell(0, 1).unwrap().value, CellValue::Bool(true));
        form.controls[0].editing.locked = false;
        let clicked = runtime.dispatch(
            &mut document, worksheet,
            WorkbookExecution::BoundControl {
                runner: &mut runner, form: &mut form, index: 0,
                input: BoundFormInput::Toggle(Some(false)),
            },
            &mut Default::default(), None, &mut true,
        ).unwrap();
        assert_eq!(clicked.immediate_output, ["change\tFalse", "click\tFalse"]);
        let sheet = worksheet_by_id(document.presentation(), worksheet).unwrap();
        assert_eq!(sheet.cell(0, 1).unwrap().value, CellValue::Bool(false));
        assert!(document.undo());
        let sheet = worksheet_by_id(document.presentation(), worksheet).unwrap();
        assert_eq!(sheet.cell(0, 1).unwrap().value, CellValue::Bool(true));
    }

    #[test]
    fn saves_textbox_control_sources_in_root_and_frame_xlsm_copies() {
        use super::super::{
            MAX_PROJECT_BYTES, ProjectCopyEdit, inspect_project, read_stream, save_project_copy,
            writer,
        };
        use super::{ControlEdit, ControlTarget};
        use crate::vba_host::run_workbook_macro;
        use ibis_formats::{Kind, blank_file, open};

        let blank = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = ibis_doc_model::Document::new(blank.presentation);
        let worksheet = document.presentation().slides[0].id;
        run_workbook_macro(
            &mut document,
            worksheet,
            r#"
Sub Setup()
    Range("A1").Value = "root value"
    Range("B1").Value = "nested value"
    Names.Add Name:="BoundText", RefersTo:="=Sheet1!$B$1"
End Sub
"#,
            "Setup",
            &[],
        )
        .unwrap();
        let package = blank
            .source
            .save_with_new_workbook_vba_project(document.presentation(), |book, sheets| {
                let create = || -> Result<Vec<u8>, String> {
                    let project =
                        writer::create_workbook_project("Sub Main()\nEnd Sub", book, sheets)
                            .and_then(writer::append_blank_form)?;
                    let project = writer::edit_form_controls(
                        project,
                        "UserForm1",
                        &ControlEdit::Append(NewControl::TextBox),
                    )?;
                    let project = writer::edit_form_controls(
                        project,
                        "UserForm1",
                        &ControlEdit::Append(NewControl::Frame),
                    )?;
                    writer::edit_form_controls(
                        project,
                        "UserForm1",
                        &ControlEdit::AppendInFrame {
                            frame: "Frame1".into(),
                            control: NewControl::TextBox,
                        },
                    )
                };
                create().map_err(ibis_formats::Error::new)
            })
            .unwrap();
        let original = open(package).unwrap();
        let project = |source: &ibis_formats::Source| {
            source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap()
        };
        let original_bytes = project(&original.source);
        let original_modules = inspect_project(original_bytes.clone()).unwrap();
        let form = original_modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = form.design.as_ref().unwrap().as_ref().unwrap();
        let (frame_index, frame) = super::named_site(&design.sites, "Frame1").unwrap();
        let (_, textbox) = super::named_site(&design.sites, "TextBox1").unwrap();
        let child_name = design.nested_geometries(frame_index, None)[0]
            .name
            .to_owned();
        let directory = tempfile::tempdir().unwrap();
        let copy = |wb: &ibis_formats::Opened, target, source: &str, name: &str| {
            let path = directory.path().join(name);
            save_project_copy(
                &wb.source,
                &wb.presentation,
                &[],
                &[],
                &path,
                ProjectCopyEdit::EditFormControls(
                    "UserForm1".into(),
                    ControlEdit::SiteSource {
                        target,
                        binding: SiteBinding::ControlSource,
                        source: source.into(),
                    },
                ),
            )?;
            open(std::fs::read(path).unwrap()).map_err(|error| error.to_string())
        };
        let root = ControlTarget::Root(textbox.name.clone());
        let child = ControlTarget::Nested {
            container: frame.name.clone(),
            page_id: None,
            child: child_name.clone(),
        };
        let sheet = original.presentation.slides[0].id;
        SiteBinding::ControlSource
            .validate(&original.presentation, sheet, "Sheet1!$A$1")
            .unwrap();
        SiteBinding::ControlSource
            .validate(&original.presentation, sheet, "BoundText")
            .unwrap();
        for invalid in [
            "Sheet1!$A$1:$A$2",
            "[Other.xlsm]Sheet1!A1",
            "OFFSET(A1,0,0)",
        ] {
            assert!(
                SiteBinding::ControlSource
                    .validate(&original.presentation, sheet, invalid)
                    .is_err()
            );
        }
        assert!(
            copy(
                &original,
                ControlTarget::Root("Frame1".into()),
                "A1",
                "Invalid.xlsm"
            )
            .is_err()
        );
        assert!(!directory.path().join("Invalid.xlsm").exists());
        let root_copy = copy(&original, root, "Sheet1!$A$1", "Root.xlsm").unwrap();
        let nested_copy = copy(&root_copy, child.clone(), "BoundText", "Nested.xlsm").unwrap();
        let clear_copy = copy(&nested_copy, child, "", "Cleared.xlsm").unwrap();
        assert_eq!(project(&original.source), original_bytes);

        let stream_changes = |before, after| {
            let mut before = cfb::CompoundFile::open(Cursor::new(before)).unwrap();
            let mut after = cfb::CompoundFile::open(Cursor::new(after)).unwrap();
            let paths = |file: &cfb::CompoundFile<Cursor<Vec<u8>>>| {
                file.walk()
                    .filter(|entry| entry.is_stream())
                    .map(|entry| entry.path().to_owned())
                    .collect::<Vec<_>>()
            };
            assert_eq!(paths(&before), paths(&after));
            paths(&before)
                .into_iter()
                .filter(|path| {
                    read_stream(&mut before, path, MAX_PROJECT_BYTES).unwrap()
                        != read_stream(&mut after, path, MAX_PROJECT_BYTES).unwrap()
                })
                .collect::<Vec<_>>()
        };
        let root_bytes = project(&root_copy.source);
        let nested_bytes = project(&nested_copy.source);
        let cleared_bytes = project(&clear_copy.source);
        assert_eq!(
            stream_changes(original_bytes, root_bytes.clone()),
            [std::path::PathBuf::from("/UserForm1/f")]
        );
        let nested_stream = std::path::PathBuf::from(format!("/UserForm1/i{:02}/f", frame.id));
        assert_eq!(
            stream_changes(root_bytes, nested_bytes.clone()),
            [nested_stream.clone()]
        );
        assert_eq!(
            stream_changes(nested_bytes.clone(), cleared_bytes.clone()),
            [nested_stream]
        );
        for (copy, bytes, expected_source, expected_text) in [
            (nested_copy, nested_bytes, Some("BoundText"), "nested value"),
            (clear_copy, cleared_bytes, None, ""),
        ] {
            let mut modules = inspect_project(bytes).unwrap().into_iter();
            let form = modules.find(|module| module.name == "UserForm1").unwrap();
            let design = form.design.unwrap().unwrap();
            let runtime = design
                .instantiate_for_workbook(
                    "UserForm1",
                    form.form_objects.as_deref().unwrap(),
                    &copy.presentation,
                    copy.presentation.slides[0].id,
                )
                .unwrap();
            let root = runtime
                .controls
                .iter()
                .find(|control| control.name == "TextBox1")
                .unwrap();
            let child = runtime
                .controls
                .iter()
                .find(|control| control.name == child_name)
                .unwrap();
            assert_eq!(root.value, "root value");
            assert!(child.parent.is_some());
            assert_eq!(
                child
                    .editing
                    .source
                    .as_ref()
                    .map(|source| source.address.as_str()),
                expected_source
            );
            assert_eq!(child.value, expected_text);
        }
    }

    #[test]
    #[ignore = "requires IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE"]
    fn reads_an_excel_userform_row_source_without_editing_the_project() {
        use super::super::{MAX_PROJECT_BYTES, inspect_project};

        fn bound_list(design: &FormDesign) -> Option<&str> {
            if let Some(site) = design.sites.iter().find(|site| {
                site.kind == 24 && site.row_source == "A1:A12" && site.control_source.is_empty()
            }) {
                return Some(&site.row_source);
            }
            design
                .frames
                .values()
                .filter_map(|frame| frame.as_ref().ok())
                .find_map(|(layout, _)| bound_list(layout))
                .or_else(|| {
                    design
                        .multipages
                        .values()
                        .filter_map(|pages| pages.as_ref().ok())
                        .flat_map(|pages| pages.pages())
                        .find_map(|(page, _)| bound_list(&page.design))
                })
        }

        let book = ibis_formats::open(
            std::fs::read(std::env::var_os("IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE").unwrap()).unwrap(),
        )
        .unwrap();
        let bytes = book
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(bytes).unwrap();
        let source = modules
            .iter()
            .filter_map(|module| module.design.as_ref()?.as_ref().ok())
            .find_map(bound_list)
            .unwrap();
        let mut list = super::ListBox::default();
        super::form_binding::populate_rows(
            &book.presentation,
            book.presentation.slides[0].id,
            source,
            &mut list,
        )
        .unwrap();
        assert_eq!(list.items.len(), 12);
        assert_eq!([list.row_cell(0, 0), list.row_cell(1, 0), list.row_cell(2, 0)], ["January", "February", "March"]);
        assert_eq!(list.row_cell(11, 0), "December");
    }

    #[test]
    fn vba_command_button_focus_edit_preserves_every_other_stream_byte() {
        let mut blank = vec![0, 4, 4, 0];
        blank.extend([0; 14]);
        let form = FormDesign::read(blank).unwrap();
        let (design, objects) = form.append_control(&[], NewControl::CommandButton).unwrap();
        let form = FormDesign::read(design.clone()).unwrap();
        let target = super::ControlTarget::Root("CommandButton1".into());
        assert!(!form.control_command_keys(&objects, 0).unwrap().keep_focus_on_click);
        let changed = form.edit_command_focus(&objects, &target, false).unwrap();
        assert_eq!(changed.design, design);
        assert_eq!(objects.len(), changed.objects.len());
        assert_eq!(objects.iter().zip(&changed.objects).enumerate()
            .filter_map(|(i, (a, b))| (a != b).then_some((i, a ^ b)))
            .collect::<Vec<_>>(), [(5, 2)]);
        assert!(form.control_command_keys(&changed.objects, 0).unwrap().keep_focus_on_click);
        let restored = form.edit_command_focus(&changed.objects, &target, true).unwrap();
        assert_eq!(restored.objects, objects);
    }

    #[test]
    fn saves_unique_command_roles_across_userform_pages() {
        use super::super::writer;

        let project = writer::create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[])
            .and_then(writer::append_blank_form)
            .unwrap();
        let project = writer::edit_form_controls(
            project,
            "UserForm1",
            &super::ControlEdit::Append(NewControl::MultiPage),
        )
        .unwrap();
        check_command_roles(project, true);
    }

    #[test]
    #[ignore = "requires IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE"]
    fn saves_unique_command_roles_in_an_excel_userform() {
        use super::super::MAX_PROJECT_BYTES;
        let workbook = ibis_formats::open(
            std::fs::read(std::env::var_os("IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE").unwrap()).unwrap(),
        )
        .unwrap();
        check_command_roles(
            workbook
                .source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap(),
            false,
        );
    }

    fn check_command_roles(project: Vec<u8>, preview: bool) {
        use super::super::{inspect_project, writer};
        use super::{ControlEdit, ControlTarget, SiteFlag};
        use std::collections::BTreeMap;
        use std::io::Read;

        let form = |bytes| {
            inspect_project(bytes)
                .unwrap()
                .into_iter()
                .find(|module| module.name == "UserForm1")
                .unwrap()
        };
        let edit = |bytes, action| writer::edit_form_controls(bytes, "UserForm1", &action).unwrap();
        let project = edit(project, ControlEdit::Append(NewControl::CommandButton));
        let userform = form(project.clone());
        let design = userform.design.unwrap().unwrap();
        let root = design.sites.last().unwrap().name.clone();
        let (index, container) = super::named_site(&design.sites, "MultiPage1").unwrap();
        let page_id = design.editable_pages(index).first().unwrap().0;
        let project = edit(
            project,
            ControlEdit::AppendInPage {
                multi_page: container.name.clone(),
                page_id,
                control: NewControl::CommandButton,
            },
        );
        let design = form(project.clone()).design.unwrap().unwrap();
        let nested = design
            .nested_layout(index, Some(page_id))
            .unwrap()
            .0
            .sites
            .last()
            .unwrap()
            .name
            .clone();
        let root_target = ControlTarget::Root(root.clone());
        let nested_target = ControlTarget::Nested {
            container: container.name.clone(),
            page_id: Some(page_id),
            child: nested.clone(),
        };
        let role = |target, flag, enabled| ControlEdit::CommandRole {
            target,
            flag,
            enabled,
        };
        let project = edit(
            project,
            role(root_target.clone(), SiteFlag::DefaultButton, true),
        );
        let project = edit(project, role(root_target, SiteFlag::CancelButton, true));
        let updated = edit(
            project.clone(),
            role(nested_target.clone(), SiteFlag::DefaultButton, true),
        );
        let verify = |bytes, enabled| {
            let form = form(bytes);
            let design = form.design.unwrap().unwrap();
            let keys = |layout: &FormDesign, name: &str| {
                let (index, _) = super::named_site(&layout.sites, name).unwrap();
                let keys = layout.command_keys(index).unwrap();
                (keys.default, keys.cancel)
            };
            let (page, _) = design.nested_layout(index, Some(page_id)).unwrap();
            assert_eq!(keys(&design, &root), (false, true));
            assert_eq!(keys(page, &nested), (enabled, false));
            if preview {
                let form = design
                    .instantiate("UserForm1", form.form_objects.as_deref().unwrap())
                    .unwrap();
                let keys = |name: &str| {
                    let control = form
                        .controls
                        .iter()
                        .find(|control| control.name == name)
                        .unwrap();
                    let ControlKind::Button(keys) = control.kind else {
                        panic!("Expected CommandButton");
                    };
                    (keys.default, keys.cancel)
                };
                assert_eq!(keys(&root), (false, true));
                assert_eq!(keys(&nested), (enabled, false));
            }
        };
        verify(updated.clone(), true);
        verify(
            edit(
                updated.clone(),
                role(nested_target, SiteFlag::DefaultButton, false),
            ),
            false,
        );

        let streams = |bytes| {
            let mut cfb = cfb::CompoundFile::open(Cursor::new(bytes)).unwrap();
            let paths: Vec<_> = cfb
                .walk()
                .filter(|entry| entry.is_stream())
                .map(|entry| entry.path().to_owned())
                .collect();
            paths
                .into_iter()
                .map(|path| {
                    let mut bytes = Vec::new();
                    cfb.open_stream(&path)
                        .unwrap()
                        .read_to_end(&mut bytes)
                        .unwrap();
                    (path, bytes)
                })
                .collect::<BTreeMap<_, _>>()
        };
        let before = streams(project);
        let after = streams(updated);
        assert_eq!(
            before.keys().collect::<Vec<_>>(),
            after.keys().collect::<Vec<_>>()
        );
        let changed: Vec<_> = before
            .keys()
            .filter(|path| before[*path] != after[*path])
            .cloned()
            .collect();
        assert_eq!(
            changed,
            [
                std::path::PathBuf::from("/UserForm1/f"),
                std::path::PathBuf::from(format!("/UserForm1/i{:02}/i{page_id:02}/f", container.id)),
            ]
        );
        assert!(
            design
                .edit_command_role(
                    &ControlTarget::Root(container.name.clone()),
                    SiteFlag::CancelButton,
                    true,
                )
                .is_err()
        );
    }

    #[test]
    #[ignore = "requires IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE"]
    fn saves_and_reopens_a_worksheet_source_for_a_combobox_inside_a_page() {
        use super::super::{MAX_PROJECT_BYTES, inspect_project, read_stream, writer};
        use super::{ControlEdit, ControlTarget};
        let path = std::env::var_os("IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE").unwrap();
        let opened = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let original = opened
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let (parent_id, page_id) = {
            let modules = inspect_project(original.clone()).unwrap();
            let module = modules
                .iter()
                .find(|module| module.name == "UserForm1")
                .unwrap();
            let design = module.design.as_ref().unwrap().as_ref().unwrap();
            let (index, site) = super::named_site(&design.sites, "MultiPage1").unwrap();
            let page_id = design.editable_pages(index)[0].0;
            (site.id, page_id)
        };
        let original = writer::edit_form_controls(
            original,
            "UserForm1",
            &ControlEdit::AppendInPage {
                multi_page: "MultiPage1".into(),
                page_id,
                control: NewControl::ComboBox,
            },
        )
        .unwrap();
        let child_name = {
            let modules = inspect_project(original.clone()).unwrap();
            let module = modules
                .iter()
                .find(|module| module.name == "UserForm1")
                .unwrap();
            let design = module.design.as_ref().unwrap().as_ref().unwrap();
            let (index, _) = super::named_site(&design.sites, "MultiPage1").unwrap();
            let children = design.nested_geometries(index, Some(page_id));
            children.last().unwrap().name.to_owned()
        };
        let target = ControlTarget::Nested {
            container: "MultiPage1".into(),
            page_id: Some(page_id),
            child: child_name.clone(),
        };
        let source = "Sheet1!$A$1:$A$3";
        let edited = writer::edit_form_controls(
            original.clone(),
            "UserForm1",
            &ControlEdit::SiteSource {
                target,
                binding: SiteBinding::RowSource,
                source: source.into(),
            },
        )
        .unwrap();
        let mut original = cfb::CompoundFile::open(Cursor::new(original)).unwrap();
        let mut edited = cfb::CompoundFile::open(Cursor::new(edited)).unwrap();
        let paths = |file: &cfb::CompoundFile<Cursor<Vec<u8>>>| {
            file.walk()
                .filter(|entry| entry.is_stream())
                .map(|entry| entry.path().to_owned())
                .collect::<Vec<_>>()
        };
        assert_eq!(paths(&original), paths(&edited));
        let target_stream = format!("/UserForm1/i{parent_id:02}/i{page_id:02}/f");
        for path in paths(&original) {
            let before = read_stream(&mut original, &path, MAX_PROJECT_BYTES).unwrap();
            let after = read_stream(&mut edited, &path, MAX_PROJECT_BYTES).unwrap();
            if path == Path::new(&target_stream) {
                let before = FormDesign::read(before).unwrap();
                let after = FormDesign::read(after).unwrap();
                let (selected, _) = super::named_site(&after.sites, &child_name).unwrap();
                assert_eq!(
                    after.site_source(selected),
                    Some((SiteBinding::RowSource, source))
                );
                assert_eq!(before.sites.len(), after.sites.len());
                for (index, (old, new)) in before.sites.iter().zip(&after.sites).enumerate() {
                    if index != selected {
                        assert_eq!(
                            before.bytes[old.record.clone()],
                            after.bytes[new.record.clone()]
                        );
                    }
                }
            } else {
                assert_eq!(before, after, "{path:?}");
            }
        }
    }

    #[test]
    fn adds_and_clears_site_text_without_changing_opaque_license_and_sources() {
        let mask = (1u32 << 0) | (1 << 8) | (1 << 9) | (1 << 12) | (1 << 13) | (1 << 14);
        let mut body = mask.to_le_bytes().to_vec();
        body.extend(0x8000_0004u32.to_le_bytes());
        body.extend([1, 0, 0xe7, 0x39]); // GroupID and undefined alignment bytes.
        for _ in 0..3 {
            body.extend(0x8000_0004u32.to_le_bytes());
        }
        body.extend(b"Demo");
        body.extend([0; 8]); // Position.
        body.extend(b"key!bindrows");
        let original = super::persisted_record(0, &body).unwrap();
        let edited = super::set_site_string(&original, 1, "分類\r\n🙂").unwrap();
        let edited = super::set_site_string(&edited, 11, "表示するヒント").unwrap();
        assert!(edited.ends_with(b"key!bindrows"));
        let cleared = super::set_site_string(&edited, 11, "").unwrap();
        let cleared = super::set_site_string(&cleared, 1, "").unwrap();
        assert_eq!(cleared, original);
        assert!(super::set_site_string(&original, 1, "NUL\0").is_err());
    }

    #[test]
    #[ignore = "requires IBIS_VBA_FRAME_NATIVE_FIXTURE and IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE"]
    fn saves_native_control_site_text_without_replacing_its_objects_or_siblings() {
        use super::super::{MAX_PROJECT_BYTES, inspect_project, read_stream, writer};
        use super::{ControlEdit, ControlTarget};
        let project_from = |key| {
            let path = std::env::var_os(key).unwrap();
            let book = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
            book.source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap()
        };
        let frame = project_from("IBIS_VBA_FRAME_NATIVE_FIXTURE");
        let native = project_from("IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE");
        let modules = inspect_project(native.clone()).unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = module.design.as_ref().unwrap().as_ref().unwrap();
        let (multi_page, parent_site) = super::named_site(&design.sites, "MultiPage1").unwrap();
        let page_id = design
            .editable_pages(multi_page)
            .into_iter()
            .find(|(_, name)| *name == "Page2")
            .unwrap()
            .0;
        let page = writer::edit_form_controls(
            native.clone(),
            "UserForm1",
            &ControlEdit::AppendInPage {
                multi_page: "MultiPage1".into(),
                page_id,
                control: NewControl::Label,
            },
        )
        .unwrap();
        let modules = inspect_project(page.clone()).unwrap();
        let form = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = form.design.as_ref().unwrap().as_ref().unwrap();
        let children = design.nested_geometries(multi_page, Some(page_id));
        let page_child = children.last().unwrap().name.to_owned();
        let cases = [
            (
                native,
                "UserForm1",
                ControlTarget::Root("TabStrip1".into()),
                "/UserForm1".to_owned(),
            ),
            (
                frame,
                "UserForm2",
                ControlTarget::Nested {
                    container: "Frame1".into(),
                    page_id: None,
                    child: "CommandButton1".into(),
                },
                "/UserForm2/i04".to_owned(),
            ),
            (
                page,
                "UserForm1",
                ControlTarget::Nested {
                    container: "MultiPage1".into(),
                    page_id: Some(page_id),
                    child: page_child,
                },
                format!("/UserForm1/i{:02}/i{page_id:02}", parent_site.id),
            ),
        ];
        for (project, form, target, storage) in cases {
            let tag = "商品 🙂\r\n2027";
            let tooltip = "クリックして確認";
            let result = writer::edit_form_controls(
                project.clone(),
                form,
                &ControlEdit::SiteText {
                    target: target.clone(),
                    tag: tag.into(),
                    tooltip: tooltip.into(),
                },
            )
            .unwrap();
            let mut original = cfb::CompoundFile::open(Cursor::new(project)).unwrap();
            let mut edited = cfb::CompoundFile::open(Cursor::new(result)).unwrap();
            let paths: Vec<_> = original
                .walk()
                .filter(|entry| entry.is_stream())
                .map(|entry| entry.path().to_owned())
                .collect();
            assert_eq!(
                paths.len(),
                edited.walk().filter(|entry| entry.is_stream()).count()
            );
            let target_site = match target {
                ControlTarget::Root(name) => name,
                ControlTarget::Nested { child, .. } => child,
            };
            for path in paths {
                let before = read_stream(&mut original, &path, MAX_PROJECT_BYTES).unwrap();
                let after = read_stream(&mut edited, &path, MAX_PROJECT_BYTES).unwrap();
                if path == Path::new(&storage).join("f") {
                    let before = FormDesign::read(before).unwrap();
                    let after = FormDesign::read(after).unwrap();
                    let (index, _) = super::named_site(&after.sites, &target_site).unwrap();
                    assert_eq!(after.site_text(index), Some((tag, tooltip)));
                    assert_eq!(before.sites.len(), after.sites.len());
                    for (i, (old, new)) in before.sites.iter().zip(&after.sites).enumerate() {
                        assert_eq!((old.id, old.object_length), (new.id, new.object_length));
                        if i != index {
                            assert_eq!(
                                before.bytes[old.record.clone()],
                                after.bytes[new.record.clone()]
                            );
                        }
                    }
                    assert_eq!(before.position(index), after.position(index));
                } else {
                    assert_eq!(before, after, "{}", path.display());
                }
            }
        }
    }

    #[test]
    fn frame_children_use_the_parent_namespace_and_storage_tab_order() {
        let blank = [0, 4, 4, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
        let root = FormDesign::read(blank.to_vec()).unwrap();
        let (parent, objects) = root.append_control(&[], NewControl::CommandButton).unwrap();
        let root = FormDesign::read(parent).unwrap();
        let (parent, frame_id, _) = root.append_container(&objects, NewControl::Frame).unwrap();
        let mut root = FormDesign::read(parent).unwrap();
        root.frames.insert(
            frame_id,
            Ok((FormDesign::read(blank.to_vec()).unwrap(), Vec::new())),
        );
        assert!(!root.can_append_in_frame(0));
        assert!(root.can_append_in_frame(1));
        assert!(root.append_in_frame("Missing", NewControl::Label).is_err());
        assert!(
            root.append_in_frame("CommandButton1", NewControl::Label)
                .is_err()
        );
        let nested_frame = root.append_in_frame("Frame1", NewControl::Frame).unwrap();
        let metadata = nested_frame.container.unwrap();
        assert_eq!(metadata.name, "Frame2");
        assert!(metadata.id > frame_id);
        assert!(nested_frame.objects.is_empty());
        let appended = root
            .append_in_frame("frame1", NewControl::CommandButton)
            .unwrap();
        assert_eq!(appended.id, frame_id);
        let child = FormDesign::read(appended.design).unwrap();
        assert_eq!(child.sites[0].name, "CommandButton2");
        assert_eq!(child.sites[0].tab_index, 0);
        assert!(child.sites[0].id > frame_id);
        let mut edited = FormDesign::read(appended.parent_design).unwrap();
        assert_eq!(
            edited.bytes[edited.site_records.clone()],
            root.bytes[root.site_records.clone()]
        );
        let child_id = child.sites[0].id;
        edited
            .frames
            .insert(frame_id, Ok((child, appended.objects)));
        let form = edited.instantiate("UserForm1", &objects).unwrap();
        assert_eq!(form.controls[0].parent, None);
        assert_eq!(form.controls[2].parent, Some(1));
        let control = edited.nested_geometries(1, None);
        assert_eq!(control[0].name, "CommandButton2");
        let geometry = edited
            .edit_nested_geometry(
                "Frame1",
                None,
                "CommandButton2",
                (36., 18.),
                Some((108., 36.)),
            )
            .unwrap();
        assert_eq!(geometry.parent_id, frame_id);
        let child = FormDesign::read(geometry.design.unwrap()).unwrap();
        let form = child
            .instantiate("Frame1", &geometry.objects.unwrap())
            .unwrap();
        assert_eq!((form.controls[0].left, form.controls[0].top), (36., 18.));
        assert_eq!(
            (form.controls[0].width, form.controls[0].height),
            (108., 36.)
        );
        assert!(
            edited
                .edit_nested_geometry("Frame1", None, "Missing", (0., 0.), None)
                .is_err()
        );
        let text = edited
            .edit_nested_text("Frame1", None, "CommandButton2", "確認 🙂")
            .unwrap();
        assert_eq!(text.parent_id, frame_id);
        let child = FormDesign::read(text.design.unwrap()).unwrap();
        let form = child.instantiate("Frame1", &text.objects.unwrap()).unwrap();
        assert_eq!(form.controls[0].name, "CommandButton2");
        assert_eq!(form.controls[0].caption, "確認 🙂");
        assert!(
            edited
                .edit_nested_text("Frame1", None, "CommandButton2", "NUL\0")
                .is_err()
        );
        let target = super::ControlTarget::Nested {
            container: "Frame1".into(),
            page_id: None,
            child: "CommandButton2".into(),
        };
        assert!(
            edited
                .rename_control(&target, "CommandButton2")
                .unwrap()
                .is_none()
        );
        assert!(edited.rename_control(&target, "commandbutton1").is_err());
        assert!(edited.rename_control(&target, "For").is_err());
        assert!(edited.rename_control(&target, "1Button").is_err());
        assert!(edited.rename_control(&target, "_Button").is_err());
        assert!(edited.rename_control(&target, &"A".repeat(41)).is_err());
        assert!(edited.rename_control(&target, &"A".repeat(40)).is_ok());
        let renamed = edited
            .rename_control(&target, "COMMANDBUTTON2")
            .unwrap()
            .unwrap();
        let child = FormDesign::read(renamed.design).unwrap();
        assert_eq!(
            (child.sites[0].name.as_str(), child.sites[0].id),
            ("COMMANDBUTTON2", child_id)
        );
        let flags = edited
            .edit_site_flags(&target, Some(false), Some(false))
            .unwrap();
        let child = FormDesign::read(flags.design).unwrap();
        assert_eq!(child.site_flag(0, super::SiteFlag::Visible), Some(false));
        assert_eq!(child.site_flag(0, super::SiteFlag::TabStop), Some(false));
        assert!(
            edited
                .edit_site_tab_order(&target, super::TabOrderDirection::Earlier)
                .is_err()
        );
        let (parent, _) = edited
            .append_control(&objects, NewControl::CommandButton)
            .unwrap();
        let root = FormDesign::read(parent).unwrap();
        assert_eq!(root.sites[2].name, "CommandButton3");
        assert!(root.sites[2].id > child_id);
    }

    #[test]
    fn adds_a_control_only_to_the_requested_multi_page_page() {
        use super::super::{MAX_PROJECT_BYTES, inspect_project, writer};
        use super::ControlEdit;
        let template =
            ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
                .unwrap();
        let bytes = template
            .source
            .save_with_new_workbook_vba_project(&template.presentation, |book, sheets| {
                writer::create_workbook_project("Sub Main()\nEnd Sub", book, sheets)
                    .and_then(writer::append_blank_form)
                    .map_err(ibis_formats::Error::new)
            })
            .unwrap();
        let workbook = ibis_formats::open(bytes).unwrap();
        let source = workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let source = writer::edit_form_controls(
            source,
            "UserForm1",
            &ControlEdit::Append(NewControl::MultiPage),
        )
        .unwrap();
        let modules = inspect_project(source.clone()).unwrap();
        let before = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = before.design.as_ref().unwrap().as_ref().unwrap();
        let pages = design.editable_pages(0);
        assert_eq!(
            pages.iter().map(|(_, name)| *name).collect::<Vec<_>>(),
            ["Page1", "Page2"]
        );
        assert!(
            design
                .append_in_page("MultiPage1", 0, NewControl::Label)
                .is_err()
        );
        assert!(
            design
                .append_in_page("Missing", pages[1].0, NewControl::Label)
                .is_err()
        );
        let changed = writer::edit_form_controls(
            source,
            "UserForm1",
            &ControlEdit::AppendInPage {
                multi_page: "MultiPage1".into(),
                page_id: pages[1].0,
                control: NewControl::Label,
            },
        )
        .unwrap();
        let changed = writer::edit_form_controls(
            changed,
            "UserForm1",
            &ControlEdit::NestedGeometry {
                container: "MultiPage1".into(),
                page_id: Some(pages[1].0),
                child: "Label1".into(),
                position: (18., 36.),
                size: Some((126., 54.)),
            },
        )
        .unwrap();
        let modules = inspect_project(changed.clone()).unwrap();
        let after = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let runtime = after
            .design
            .as_ref()
            .unwrap()
            .as_ref()
            .unwrap()
            .instantiate(&after.name, after.form_objects.as_ref().unwrap())
            .unwrap();
        assert_eq!(runtime.controls.len(), 4);
        assert_eq!(runtime.controls[1].name, "Page1");
        assert_eq!(runtime.controls[2].name, "Page2");
        assert_eq!(runtime.controls[3].name, "Label1");
        assert_eq!(runtime.controls[3].parent, Some(2));
        assert_eq!(runtime.controls[3].tab_index, 0);
        assert_eq!(
            (runtime.controls[3].left, runtime.controls[3].top),
            (18., 36.)
        );
        assert_eq!(
            (runtime.controls[3].width, runtime.controls[3].height),
            (126., 54.)
        );
        let renamed = writer::edit_form_controls(
            changed,
            "UserForm1",
            &ControlEdit::RenameControl {
                target: super::ControlTarget::Nested {
                    container: "MultiPage1".into(),
                    page_id: Some(pages[1].0),
                    child: "Label1".into(),
                },
                name: "明細_2".into(),
            },
        )
        .unwrap();
        let with_page = writer::edit_form_controls(
            renamed,
            "UserForm1",
            &ControlEdit::AppendPage {
                multi_page: "MultiPage1".into(),
            },
        )
        .unwrap();
        let modules = inspect_project(with_page.clone()).unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let layout = module.design.as_ref().unwrap().as_ref().unwrap();
        assert_eq!(
            layout.nested_geometries(0, Some(pages[1].0))[0].name,
            "明細_2"
        );
        assert!(layout.nested_geometries(0, Some(pages[0].0)).is_empty());
        let updated_pages = layout.editable_pages(0);
        assert_eq!(&updated_pages[..2], &pages);
        assert_eq!(updated_pages.len(), 3);
        let (id, name) = updated_pages[2];
        assert_eq!(name, "Page3");
        assert_eq!(layout.page_tab(0, id).unwrap().caption, "Page3");
        assert!(layout.nested_geometries(0, Some(id)).is_empty());
        let remove_page = |project, page_id| {
            writer::edit_form_controls(
                project,
                "UserForm1",
                &ControlEdit::RemovePage {
                    multi_page: "MultiPage1".into(),
                    page_id,
                },
            )
        };
        assert!(remove_page(with_page.clone(), pages[1].0).is_err());
        let without_first = remove_page(with_page, pages[0].0).unwrap();
        let modules = inspect_project(without_first.clone()).unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let layout = module.design.as_ref().unwrap().as_ref().unwrap();
        let view = layout
            .instantiate(&module.name, module.form_objects.as_ref().unwrap())
            .unwrap();
        let tabs = view.controls[0].tabs.as_ref().unwrap();
        assert_eq!(tabs.selected, 0);
        assert_eq!(tabs.items[0].name, "Page2");
        assert_eq!(layout.editable_pages(0), [pages[1], (id, "Page3")]);
        assert!(layout.nested_layout(0, Some(pages[0].0)).is_err());
        assert_eq!(
            layout.nested_geometries(0, Some(pages[1].0))[0].name,
            "明細_2"
        );
        let without_third = remove_page(without_first, id).unwrap();
        // Page2 is occupied, so the UI cannot remove it. Remove its Label first
        // to exercise the separate check that forbids deleting the last Page.
        let last = writer::edit_form_controls(
            without_third,
            "UserForm1",
            &ControlEdit::RemoveNested {
                container: "MultiPage1".into(),
                page_id: Some(pages[1].0),
                child: "明細_2".into(),
            },
        )
        .unwrap();
        assert!(remove_page(last, pages[1].0).is_err());
    }

    #[test]
    #[ignore = "requires IBIS_VBA_FRAME_NATIVE_FIXTURE and IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE"]
    fn edits_native_nested_site_flags_and_only_touches_the_child_design_stream() {
        use super::super::{MAX_PROJECT_BYTES, inspect_project, read_stream, writer};
        use super::{ControlEdit, ControlTarget, SiteFlag};
        let project_from = |key| {
            let path = std::env::var_os(key).unwrap();
            let book = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
            book.source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap()
        };
        let frame = project_from("IBIS_VBA_FRAME_NATIVE_FIXTURE");
        let native = project_from("IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE");
        let modules = inspect_project(native.clone()).unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let layout = module.design.as_ref().unwrap().as_ref().unwrap();
        let (index, site) = super::named_site(&layout.sites, "MultiPage1").unwrap();
        let page_id = layout
            .editable_pages(index)
            .into_iter()
            .find(|(_, name)| *name == "Page2")
            .unwrap()
            .0;
        let page_path = format!("/UserForm1/i{:02}/i{page_id:02}/f", site.id);
        let page = writer::edit_form_controls(
            native,
            "UserForm1",
            &ControlEdit::AppendInPage {
                multi_page: "MultiPage1".into(),
                page_id,
                control: NewControl::ComboBox,
            },
        )
        .unwrap();
        let modules = inspect_project(page.clone()).unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let layout = module.design.as_ref().unwrap().as_ref().unwrap();
        let controls = layout.nested_geometries(index, Some(page_id));
        let combo_box = controls.last().unwrap().name.to_owned();
        for (project, form, container, page_id, child, stream) in [
            (
                frame,
                "UserForm2",
                "Frame1",
                None,
                "CommandButton1".to_owned(),
                "/UserForm2/i04/f".to_owned(),
            ),
            (
                page,
                "UserForm1",
                "MultiPage1",
                Some(page_id),
                combo_box,
                page_path,
            ),
        ] {
            let mut before = cfb::CompoundFile::open(Cursor::new(project.clone())).unwrap();
            let bytes = read_stream(&mut before, Path::new(&stream), MAX_PROJECT_BYTES).unwrap();
            let original = FormDesign::read(bytes).unwrap();
            let (index, _) = super::named_site(&original.sites, &child).unwrap();
            let visible = !original.site_flag(index, SiteFlag::Visible).unwrap();
            let tab_stop = !original.site_flag(index, SiteFlag::TabStop).unwrap();
            let edited = writer::edit_form_controls(
                project,
                form,
                &ControlEdit::SiteFlags {
                    target: ControlTarget::Nested {
                        container: container.into(),
                        page_id,
                        child,
                    },
                    visible: Some(visible),
                    tab_stop: Some(tab_stop),
                },
            )
            .unwrap();
            let mut after = cfb::CompoundFile::open(Cursor::new(edited)).unwrap();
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
                let old = read_stream(&mut before, &path, MAX_PROJECT_BYTES).unwrap();
                let new = read_stream(&mut after, &path, MAX_PROJECT_BYTES).unwrap();
                if path == Path::new(&stream) {
                    let edited = FormDesign::read(new).unwrap();
                    assert_eq!(edited.site_flag(index, SiteFlag::Visible), Some(visible));
                    assert_eq!(edited.site_flag(index, SiteFlag::TabStop), Some(tab_stop));
                    assert_eq!(original.sites[index].id, edited.sites[index].id);
                    assert_eq!(
                        original.sites[index].tab_index,
                        edited.sites[index].tab_index
                    );
                    assert_eq!(original.position(index), edited.position(index));
                    for (i, (a, b)) in original.sites.iter().zip(&edited.sites).enumerate() {
                        if i != index {
                            assert_eq!(old[a.record.clone()], edited.bytes[b.record.clone()]);
                        }
                    }
                } else {
                    assert_eq!(old, new, "{}", path.display());
                }
            }
        }
    }

    #[test]
    #[ignore = "requires IBIS_VBA_FRAME_NATIVE_FIXTURE and IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE"]
    fn edits_native_nested_geometry_without_replacing_other_bytes() {
        use super::super::{MAX_PROJECT_BYTES, inspect_project, read_stream, writer};
        use super::ControlEdit;

        let read_input = |key| {
            let path = std::env::var_os(key).unwrap();
            let book = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
            book.source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap()
        };
        let frame = read_input("IBIS_VBA_FRAME_NATIVE_FIXTURE");
        let multi_page = read_input("IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE");
        let modules = inspect_project(multi_page.clone()).unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = module.design.as_ref().unwrap().as_ref().unwrap();
        let multi_page_index = design
            .sites
            .iter()
            .position(|site| site.name == "MultiPage1")
            .unwrap();
        let pages = design.editable_pages(multi_page_index);
        let second_page = pages.iter().find(|(_, name)| *name == "Page2").unwrap().0;
        let multi_page = writer::edit_form_controls(
            multi_page,
            "UserForm1",
            &ControlEdit::AppendInPage {
                multi_page: "MultiPage1".into(),
                page_id: second_page,
                control: NewControl::Label,
            },
        )
        .unwrap();
        let cases = [
            (frame, "UserForm2", "Frame1", None, "CommandButton1"),
            (
                multi_page,
                "UserForm1",
                "MultiPage1",
                Some(second_page),
                "Label2",
            ),
        ];
        for (project, form, container, page_id, expected_child) in cases {
            let modules = inspect_project(project.clone()).unwrap();
            let module = modules.iter().find(|module| module.name == form).unwrap();
            let layout = module.design.as_ref().unwrap().as_ref().unwrap();
            let (index, site) = super::named_site(&layout.sites, container).unwrap();
            let children = layout.nested_geometries(index, page_id);
            let expected = children.last().unwrap();
            // The native sample can already contain Label1 in another storage.
            // Select the added control by its resolved name, regardless of its suffix.
            assert!(
                expected.name == expected_child
                    || (page_id.is_some() && expected.name.starts_with("Label"))
            );
            let mut storage = Path::new("/").join(form).join(format!("i{:02}", site.id));
            if let Some(id) = page_id {
                storage = storage.join(format!("i{id:02}"));
            }
            let edited = writer::edit_form_controls(
                project.clone(),
                form,
                &ControlEdit::NestedGeometry {
                    container: container.into(),
                    page_id,
                    child: expected.name.into(),
                    position: (36., 54.),
                    size: Some((108., 36.)),
                },
            )
            .unwrap();
            let mut before = cfb::CompoundFile::open(Cursor::new(project)).unwrap();
            let mut after = cfb::CompoundFile::open(Cursor::new(edited)).unwrap();
            let paths: Vec<_> = before
                .walk()
                .filter(|entry| entry.is_stream())
                .map(|entry| entry.path().to_owned())
                .collect();
            assert_eq!(
                paths.len(),
                after.walk().filter(|entry| entry.is_stream()).count()
            );
            let (child_layout, child_objects) = layout.nested_layout(index, page_id).unwrap();
            let (child_index, child_site) =
                super::named_site(&child_layout.sites, expected.name).unwrap();
            let position = child_site.position.unwrap();
            let size = child_layout
                .control_size_range(child_objects, child_index)
                .unwrap();
            for path in paths {
                let a = read_stream(&mut before, &path, MAX_PROJECT_BYTES).unwrap();
                let b = read_stream(&mut after, &path, MAX_PROJECT_BYTES).unwrap();
                if path == storage.join("f") {
                    assert_eq!(a[..position], b[..position]);
                    assert_eq!(a[position + 8..], b[position + 8..]);
                    let layout = FormDesign::read(b).unwrap();
                    assert_eq!(layout.position(child_index), Some((36., 54.)));
                } else if path == storage.join("o") {
                    assert_eq!(a[..size.start], b[..size.start]);
                    assert_eq!(a[size.end..], b[size.end..]);
                    assert_eq!(
                        child_layout.control_size(&b, child_index).unwrap(),
                        (108., 36.)
                    );
                } else {
                    assert_eq!(a, b, "{}", path.display());
                }
            }
        }
    }

    #[test]
    #[ignore = "requires IBIS_VBA_FRAME_NATIVE_FIXTURE and IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE"]
    fn removes_streamed_controls_from_native_frame_and_page_without_changing_survivors() {
        use super::super::{MAX_PROJECT_BYTES, inspect_project, read_stream, references, writer};
        use super::ControlEdit;
        let read_input = |key| {
            let path = std::env::var_os(key).unwrap();
            let book = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
            book.source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap()
        };
        let frame = read_input("IBIS_VBA_FRAME_NATIVE_FIXTURE");
        let multi_page = read_input("IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE");
        let modules = inspect_project(multi_page.clone()).unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let layout = module.design.as_ref().unwrap().as_ref().unwrap();
        let (index, _) = super::named_site(&layout.sites, "MultiPage1").unwrap();
        let page_id = layout
            .editable_pages(index)
            .into_iter()
            .find(|(_, name)| *name == "Page2")
            .unwrap()
            .0;
        for (project, module_name, container, page) in [
            (frame, "UserForm2", "Frame1", None),
            (multi_page, "UserForm1", "MultiPage1", Some(page_id)),
        ] {
            let append = |project, control| {
                writer::edit_form_controls(
                    project,
                    module_name,
                    &match page {
                        None => ControlEdit::AppendInFrame {
                            frame: container.into(),
                            control,
                        },
                        Some(page_id) => ControlEdit::AppendInPage {
                            multi_page: container.into(),
                            page_id,
                            control,
                        },
                    },
                )
                .unwrap()
            };
            let project = append(
                append(project, NewControl::Label),
                NewControl::CommandButton,
            );
            let all_modules = inspect_project(project.clone()).unwrap();
            let module = all_modules
                .iter()
                .find(|module| module.name == module_name)
                .unwrap();
            let root = module.design.as_ref().unwrap().as_ref().unwrap();
            let (index, site) = super::named_site(&root.sites, container).unwrap();
            let (design, objects) = root.nested_layout(index, page).unwrap();
            let remove_index = design.sites.len() - 2;
            let removed = &design.sites[remove_index];
            let mut storage = Path::new("/")
                .join(module_name)
                .join(format!("i{:02}", site.id));
            if let Some(id) = page {
                storage = storage.join(format!("i{id:02}"));
            }
            let remove = |child: &str| {
                writer::edit_form_controls(
                    project.clone(),
                    module_name,
                    &ControlEdit::RemoveNested {
                        container: container.into(),
                        page_id: page,
                        child: child.into(),
                    },
                )
            };
            assert!(remove("Missing").is_err());
            let edited = remove(&removed.name).unwrap();
            assert_eq!(
                references::inspect(&project).unwrap(),
                references::inspect(&edited).unwrap()
            );
            let original_sources: Vec<_> = all_modules
                .iter()
                .map(|module| (&module.name, &module.source))
                .collect();
            let after_modules = inspect_project(edited.clone()).unwrap();
            let edited_sources: Vec<_> = after_modules
                .iter()
                .map(|module| (&module.name, &module.source))
                .collect();
            assert_eq!(original_sources, edited_sources);
            let mut before = cfb::CompoundFile::open(Cursor::new(project.clone())).unwrap();
            let mut after = cfb::CompoundFile::open(Cursor::new(edited)).unwrap();
            let before_paths: Vec<_> = before
                .walk()
                .filter(|entry| entry.is_stream())
                .map(|entry| entry.path().to_owned())
                .collect();
            for path in before_paths {
                if path.starts_with("/VBA") {
                    if path
                        .file_name()
                        .unwrap()
                        .to_str()
                        .unwrap()
                        .starts_with("__SRP_")
                    {
                        assert!(!after.is_stream(&path));
                    }
                    continue;
                }
                let old = read_stream(&mut before, &path, MAX_PROJECT_BYTES).unwrap();
                let new = read_stream(&mut after, &path, MAX_PROJECT_BYTES).unwrap();
                if path == storage.join("f") {
                    let survivor = FormDesign::read(new).unwrap();
                    assert_eq!(survivor.sites.len() + 1, design.sites.len());
                    assert_eq!(
                        super::site_id_layout(&old),
                        super::site_id_layout(&survivor.bytes)
                    );
                    for (actual, expected) in survivor
                        .sites
                        .iter()
                        .zip(design.sites.iter().filter(|site| site.id != removed.id))
                    {
                        assert_eq!(
                            survivor.bytes[actual.record.clone()],
                            old[expected.record.clone()]
                        );
                    }
                } else if path == storage.join("o") {
                    let range = design.streamed_object(objects, remove_index).unwrap();
                    assert_eq!(new.len() + range.len(), old.len());
                    assert_eq!(new[..range.start], old[..range.start]);
                    assert_eq!(new[range.start..], old[range.end..]);
                } else {
                    assert_eq!(old, new, "{}", path.display());
                }
            }
        }
    }

    #[test]
    #[ignore = "requires IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE with Excel-authored MultiPage1 and Page2"]
    fn saves_a_control_into_a_native_page_and_preserves_other_storages() {
        use super::super::{
            MAX_PROJECT_BYTES, ProjectCopyEdit, inspect_project, read_stream, save_project_copy,
        };
        use super::ControlEdit;
        let input = std::env::var_os("IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(input).unwrap()).unwrap();
        let read_project = |source: &ibis_formats::Source| {
            source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap()
        };
        let source = read_project(&workbook.source);
        let modules = inspect_project(source.clone()).unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = module.design.as_ref().unwrap().as_ref().unwrap();
        let index = design
            .sites
            .iter()
            .position(|site| site.name == "MultiPage1")
            .unwrap();
        let pages = design.editable_pages(index);
        let page_id = pages.iter().find(|(_, name)| *name == "Page2").unwrap().0;
        let multi_page = Path::new("/UserForm1").join(format!("i{:02}", design.sites[index].id));
        let page = multi_page.join(format!("i{page_id:02}"));
        let directory = tempfile::tempdir().unwrap();
        let output = std::env::var_os("IBIS_VBA_MULTI_PAGE_CHILD_OUTPUT")
            .map(std::path::PathBuf::from)
            .unwrap_or_else(|| directory.path().join("AddedPageControl.xlsm"));
        save_project_copy(
            &workbook.source,
            &workbook.presentation,
            &[],
            &[],
            &output,
            ProjectCopyEdit::EditFormControls(
                module.name.clone(),
                ControlEdit::AppendInPage {
                    multi_page: "MultiPage1".into(),
                    page_id,
                    control: NewControl::CommandButton,
                },
            ),
        )
        .unwrap();
        let saved = ibis_formats::open(std::fs::read(output).unwrap()).unwrap();
        let mut old = cfb::CompoundFile::open(Cursor::new(source)).unwrap();
        let mut new = cfb::CompoundFile::open(Cursor::new(read_project(&saved.source))).unwrap();
        let paths: Vec<_> = old
            .walk()
            .filter(|entry| entry.is_stream())
            .map(|entry| entry.path().to_owned())
            .collect();
        assert_eq!(
            paths.len(),
            new.walk().filter(|entry| entry.is_stream()).count()
        );
        for path in paths {
            let a = read_stream(&mut old, &path, MAX_PROJECT_BYTES).unwrap();
            let b = read_stream(&mut new, &path, MAX_PROJECT_BYTES).unwrap();
            if path == Path::new("/UserForm1/f") || path == multi_page.join("f") {
                let (_, offset, previous) = super::site_id_layout(&a);
                assert!(super::site_id_layout(&b).2 > previous);
                assert_eq!(a[..offset], b[..offset]);
                assert_eq!(a[offset + 4..], b[offset + 4..]);
            } else if path == page.join("f") {
                let old = FormDesign::read(a).unwrap();
                let new = FormDesign::read(b).unwrap();
                assert!(old.sites.is_empty());
                assert_eq!(new.sites.len(), 1);
                assert!(new.sites[0].id > page_id);
                assert_eq!(new.sites[0].tab_index, 0);
                assert_eq!(new.sites[0].kind, 17);
            } else if path == page.join("o") {
                assert!(a.is_empty() && !b.is_empty());
            } else {
                assert_eq!(a, b, "{}", path.display());
            }
        }
    }

    #[test]
    #[ignore = "requires IBIS_VBA_FRAME_NATIVE_FIXTURE with Frame1 and CommandButton1"]
    fn saves_a_control_inside_an_excel_frame_without_replacing_other_streams() {
        use super::super::{
            MAX_PROJECT_BYTES, ProjectCopyEdit, inspect_project, read_stream, save_project_copy,
        };
        use super::ControlEdit;
        let input = std::env::var_os("IBIS_VBA_FRAME_NATIVE_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(input).unwrap()).unwrap();
        let original = workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let temporary = tempfile::tempdir().unwrap();
        let target = std::env::var_os("IBIS_VBA_FRAME_CHILD_OUTPUT")
            .map(std::path::PathBuf::from)
            .unwrap_or_else(|| temporary.path().join("FrameChild.xlsm"));
        save_project_copy(
            &workbook.source,
            &workbook.presentation,
            &[],
            &[],
            &target,
            ProjectCopyEdit::EditFormControls(
                "UserForm2".into(),
                ControlEdit::AppendInFrame {
                    frame: "Frame1".into(),
                    control: NewControl::CommandButton,
                },
            ),
        )
        .unwrap();
        let workbook = ibis_formats::open(std::fs::read(target).unwrap()).unwrap();
        let edited = workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let mut before = cfb::CompoundFile::open(Cursor::new(original)).unwrap();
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
            let old = read_stream(&mut before, &path, MAX_PROJECT_BYTES).unwrap();
            let new = read_stream(&mut after, &path, MAX_PROJECT_BYTES).unwrap();
            match path.as_path() {
                path if path == Path::new("/UserForm2/f") => {
                    let (_, offset, old_id) = super::site_id_layout(&old);
                    let (_, _, new_id) = super::site_id_layout(&new);
                    assert!(new_id > old_id);
                    assert_eq!(old[..offset], new[..offset]);
                    assert_eq!(old[offset + 4..], new[offset + 4..]);
                }
                path if path == Path::new("/UserForm2/i04/f") => {
                    let old = FormDesign::read(old).unwrap();
                    let new = FormDesign::read(new).unwrap();
                    assert_eq!(new.sites.len(), old.sites.len() + 1);
                    assert_eq!(
                        old.bytes[old.sites[0].record.clone()],
                        new.bytes[new.sites[0].record.clone()]
                    );
                    assert_eq!(new.sites[1].name, "CommandButton2");
                    assert_eq!(new.sites[1].tab_index, old.sites[0].tab_index + 1);
                    assert!(new.sites[1].id > old.sites[0].id);
                }
                path if path == Path::new("/UserForm2/i04/o") => assert!(new.starts_with(&old) && new.len() > old.len()),
                _ => assert_eq!(old, new, "{}", path.display()),
            }
        }
        let modules = inspect_project(edited).unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm2")
            .unwrap();
        let form = module
            .design
            .as_ref()
            .unwrap()
            .as_ref()
            .unwrap()
            .instantiate(&module.name, module.form_objects.as_ref().unwrap())
            .unwrap();
        assert_eq!(form.controls.len(), 3);
        assert_eq!(form.controls[2].name, "CommandButton2");
        assert_eq!(form.controls[2].parent, Some(0));
    }

    #[test]
    #[ignore = "requires IBIS_VBA_FRAME_NATIVE_FIXTURE with a Frame1 and nested control"]
    fn edits_excel_frame_caption_and_size_without_replacing_other_streams() {
        use super::super::{
            MAX_PROJECT_BYTES, ProjectCopyEdit, inspect_project, read_stream, save_project_copy,
        };
        use super::ControlEdit;
        let input = std::env::var_os("IBIS_VBA_FRAME_NATIVE_FIXTURE").unwrap();
        let mut workbook = ibis_formats::open(std::fs::read(input).unwrap()).unwrap();
        let get_project = |source: &ibis_formats::Source| {
            source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap()
        };
        let original = get_project(&workbook.source);
        let directory = tempfile::tempdir().unwrap();
        let caption = "明細 / Frame 🧪";
        let output = std::env::var_os("IBIS_VBA_FRAME_PROPERTY_OUTPUT")
            .map(std::path::PathBuf::from)
            .unwrap_or_else(|| directory.path().join("UpdatedFrame.xlsm"));
        for (edit, target) in [
            (
                ControlEdit::Text {
                    site: "Frame1".into(),
                    text: caption.into(),
                },
                directory.path().join("Caption.xlsm"),
            ),
            (
                ControlEdit::Resize {
                    site: "Frame1".into(),
                    width: 144.,
                    height: 72.,
                },
                output,
            ),
        ] {
            save_project_copy(
                &workbook.source,
                &workbook.presentation,
                &[],
                &[],
                &target,
                ProjectCopyEdit::EditFormControls("UserForm2".into(), edit),
            )
            .unwrap();
            workbook = ibis_formats::open(std::fs::read(&target).unwrap()).unwrap();
        }
        let changed = get_project(&workbook.source);
        let mut before = cfb::CompoundFile::open(Cursor::new(original)).unwrap();
        let mut after = cfb::CompoundFile::open(Cursor::new(changed.clone())).unwrap();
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
            let old = read_stream(&mut before, &path, MAX_PROJECT_BYTES).unwrap();
            let new = read_stream(&mut after, &path, MAX_PROJECT_BYTES).unwrap();
            if path == Path::new("/UserForm2/i04/f") {
                let old = FormDesign::read(old).unwrap();
                let new = FormDesign::read(new).unwrap();
                assert_eq!(new.caption(), Some(caption));
                assert_eq!(new.displayed_size(), Some((144., 72.)));
                // Test the unknown Form data before and after the three mutated
                // fields: Caption length, DisplayedSize, and Caption payload.
                let without_geometry_and_caption = |layout: &FormDesign| {
                    let mut bytes = layout.bytes.clone();
                    let caption = layout.caption_layout.as_ref().unwrap();
                    let size = layout.displayed_size_offset.unwrap();
                    bytes.drain(caption.bytes.clone());
                    bytes[size..size + 8].fill(0);
                    bytes[caption.length_offset..caption.length_offset + 4].fill(0);
                    bytes[2..4].fill(0);
                    bytes
                };
                assert_eq!(
                    without_geometry_and_caption(&old),
                    without_geometry_and_caption(&new)
                );
            } else {
                assert_eq!(old, new, "{}", path.display());
            }
        }
        let modules = inspect_project(changed).unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm2")
            .unwrap();
        let form = module
            .design
            .as_ref()
            .unwrap()
            .as_ref()
            .unwrap()
            .instantiate(&module.name, module.form_objects.as_ref().unwrap())
            .unwrap();
        assert_eq!(form.controls[0].caption, caption);
        assert_eq!(
            (form.controls[0].width, form.controls[0].height),
            (144., 72.)
        );
        assert_eq!(form.controls[1].name, "CommandButton1");
        assert_eq!(form.controls[1].parent, Some(0));
    }

    #[test]
    #[ignore = "requires IBIS_VBA_FRAME_NATIVE_FIXTURE and IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE"]
    fn edits_text_of_native_nested_controls_and_retains_unselected_records() {
        use super::super::{MAX_PROJECT_BYTES, inspect_project, read_stream, writer};
        use super::ControlEdit;
        let project_from = |key| {
            let path = std::env::var_os(key).unwrap();
            let book = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
            book.source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap()
        };
        let frame = project_from("IBIS_VBA_FRAME_NATIVE_FIXTURE");
        let native_page = project_from("IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE");
        let modules = inspect_project(native_page.clone()).unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = module.design.as_ref().unwrap().as_ref().unwrap();
        let (index, _) = super::named_site(&design.sites, "MultiPage1").unwrap();
        let page_id = design
            .editable_pages(index)
            .into_iter()
            .find(|(_, name)| *name == "Page2")
            .unwrap()
            .0;

        let edit = |project: Vec<u8>,
                    form: &str,
                    container: &str,
                    page: Option<u32>,
                    child: &str,
                    content: &str|
         -> Vec<u8> {
            let modules = inspect_project(project.clone()).unwrap();
            let module = modules.iter().find(|module| module.name == form).unwrap();
            let design = module.design.as_ref().unwrap().as_ref().unwrap();
            let (index, site) = super::named_site(&design.sites, container).unwrap();
            let (layout, objects) = design.nested_layout(index, page).unwrap();
            let (child_index, _) = super::named_site(&layout.sites, child).unwrap();
            let range = layout.streamed_object(objects, child_index).unwrap();
            let mut storage = Path::new("/").join(form).join(format!("i{:02}", site.id));
            if let Some(id) = page {
                storage = storage.join(format!("i{id:02}"));
            }
            let result = writer::edit_form_controls(
                project.clone(),
                form,
                &ControlEdit::NestedText {
                    container: container.into(),
                    page_id: page,
                    child: child.into(),
                    text: content.into(),
                },
            )
            .unwrap();
            let mut old = cfb::CompoundFile::open(Cursor::new(project)).unwrap();
            let mut new = cfb::CompoundFile::open(Cursor::new(result.clone())).unwrap();
            let paths: Vec<_> = old
                .walk()
                .filter(|entry| entry.is_stream())
                .map(|entry| entry.path().to_owned())
                .collect();
            assert_eq!(
                paths.len(),
                new.walk().filter(|entry| entry.is_stream()).count()
            );
            for path in paths {
                let before = read_stream(&mut old, &path, MAX_PROJECT_BYTES).unwrap();
                let after = read_stream(&mut new, &path, MAX_PROJECT_BYTES).unwrap();
                if path == storage.join("f") {
                    let edited = FormDesign::read(after).unwrap();
                    assert_eq!(edited.sites.len(), layout.sites.len());
                    assert_eq!(edited.sites[child_index].name, child);
                    for (i, (before_site, after_site)) in
                        layout.sites.iter().zip(&edited.sites).enumerate()
                    {
                        if i != child_index {
                            assert_eq!(
                                before[before_site.record.clone()],
                                edited.bytes[after_site.record.clone()]
                            );
                        }
                    }
                    assert_eq!(
                        before[..layout.site_data.start],
                        edited.bytes[..edited.site_data.start]
                    );
                } else if path == storage.join("o") {
                    assert!(after.starts_with(&before[..range.start]));
                    assert!(after.ends_with(&before[range.end..]));
                } else {
                    assert_eq!(before, after, "{}", path.display());
                }
            }
            let updated = inspect_project(result.clone()).unwrap();
            let updated = updated
                .iter()
                .find(|module| module.name == form)
                .unwrap()
                .design
                .as_ref()
                .unwrap()
                .as_ref()
                .unwrap();
            let (layout, objects) = updated.nested_layout(index, page).unwrap();
            assert_eq!(layout.control_text(objects, child_index).unwrap(), content);
            result
        };
        edit(
            frame,
            "UserForm2",
            "Frame1",
            None,
            "CommandButton1",
            "印刷確認 ✓",
        );
        let mut project = native_page;
        for (kind, content) in [
            (NewControl::Label, "明細"),
            (NewControl::CheckBox, "対象に含める"),
            (NewControl::OptionButton, "第一選択肢"),
            (NewControl::ToggleButton, "切り替え"),
            (NewControl::TextBox, "上段\r\n下段 🙂"),
        ] {
            project = writer::edit_form_controls(
                project,
                "UserForm1",
                &ControlEdit::AppendInPage {
                    multi_page: "MultiPage1".into(),
                    page_id,
                    control: kind,
                },
            )
            .unwrap();
            let modules = inspect_project(project.clone()).unwrap();
            let module = modules
                .iter()
                .find(|module| module.name == "UserForm1")
                .unwrap();
            let design = module.design.as_ref().unwrap().as_ref().unwrap();
            let children = design.nested_geometries(index, Some(page_id));
            let name = children.last().unwrap().name;
            project = edit(
                project,
                "UserForm1",
                "MultiPage1",
                Some(page_id),
                name,
                content,
            );
        }
    }

    #[test]
    #[ignore = "requires IBIS_VBA_FRAME_NATIVE_FIXTURE and IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE"]
    fn renames_native_controls_without_changing_storage_identity_or_source() {
        use super::super::{MAX_PROJECT_BYTES, inspect_project, read_stream, references, writer};
        use super::{ControlEdit, ControlTarget};
        let project_from = |key| {
            let path = std::env::var_os(key).unwrap();
            let book = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
            book.source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap()
        };
        let frame_project = project_from("IBIS_VBA_FRAME_NATIVE_FIXTURE");
        let modules = inspect_project(frame_project.clone()).unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm2")
            .unwrap();
        let mut frame_source = module.source.trim_end_matches('\0').to_owned();
        if !frame_source
            .to_ascii_lowercase()
            .contains("commandbutton1_click")
        {
            frame_source.push_str("\nPrivate Sub CommandButton1_Click()\nDebug.Print Me.CommandButton1.Name\nEnd Sub\n");
        }
        let frame = writer::replace_source(frame_project, "UserForm2", &frame_source).unwrap();
        let mut frame = cfb::CompoundFile::open(Cursor::new(frame)).unwrap();
        frame
            .create_stream("/VBA/__SRP_0")
            .unwrap()
            .write_all(b"stale control cache")
            .unwrap();
        frame.flush().unwrap();
        let frame = frame.into_inner().into_inner();
        let native = project_from("IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE");
        for (project, module, target, new_name, storage) in [
            (
                native,
                "UserForm1",
                ControlTarget::Root("MultiPage1".into()),
                "TaskPages",
                "/UserForm1",
            ),
            (
                frame,
                "UserForm2",
                ControlTarget::Nested {
                    container: "Frame1".into(),
                    page_id: None,
                    child: "CommandButton1".into(),
                },
                "ConfirmAction",
                "/UserForm2/i04",
            ),
        ] {
            let edited = writer::edit_form_controls(
                project.clone(),
                module,
                &ControlEdit::RenameControl {
                    target: target.clone(),
                    name: new_name.into(),
                },
            )
            .unwrap();
            assert_eq!(
                references::inspect(&project).unwrap(),
                references::inspect(&edited).unwrap()
            );
            let sources = |bytes| {
                inspect_project(bytes)
                    .unwrap()
                    .into_iter()
                    .map(|module| (module.name, module.source))
                    .collect::<Vec<_>>()
            };
            assert_eq!(sources(project.clone()), sources(edited.clone()));
            let mut before = cfb::CompoundFile::open(Cursor::new(project)).unwrap();
            let mut after = cfb::CompoundFile::open(Cursor::new(edited)).unwrap();
            let original_name = match target {
                ControlTarget::Root(name) => name,
                ControlTarget::Nested { child, .. } => child,
            };
            let paths: Vec<_> = before
                .walk()
                .filter(|entry| entry.is_stream())
                .map(|entry| entry.path().to_owned())
                .collect();
            for path in paths {
                if path.starts_with("/VBA") {
                    if path
                        .file_name()
                        .unwrap()
                        .to_str()
                        .unwrap()
                        .starts_with("__SRP_")
                    {
                        assert!(!after.is_stream(&path));
                    }
                    continue;
                }
                let old = read_stream(&mut before, &path, MAX_PROJECT_BYTES).unwrap();
                let new = read_stream(&mut after, &path, MAX_PROJECT_BYTES).unwrap();
                if path == Path::new(storage).join("f") {
                    let old = FormDesign::read(old).unwrap();
                    let new = FormDesign::read(new).unwrap();
                    let (index, old_site) = super::named_site(&old.sites, &original_name).unwrap();
                    assert_eq!(
                        (new.sites[index].name.as_str(), new.sites[index].id),
                        (new_name, old_site.id)
                    );
                    assert_eq!(old.position(index), new.position(index));
                    assert_eq!(old.site_text(index), new.site_text(index));
                    for (i, (a, b)) in old.sites.iter().zip(&new.sites).enumerate() {
                        if i != index {
                            assert_eq!(old.bytes[a.record.clone()], new.bytes[b.record.clone()]);
                        }
                    }
                } else {
                    assert_eq!(old, new, "{}", path.display());
                }
            }
        }
    }

    #[test]
    #[ignore = "requires IBIS_VBA_FRAME_NATIVE_FIXTURE and IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE"]
    fn reorders_native_nested_tabs_and_changes_only_two_index_fields() {
        use super::super::{MAX_PROJECT_BYTES, inspect_project, read_stream, writer};
        use super::{ControlEdit, ControlTarget, TabOrderDirection};
        let project_from = |key| {
            let path = std::env::var_os(key).unwrap();
            let book = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
            book.source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap()
        };
        let frame = project_from("IBIS_VBA_FRAME_NATIVE_FIXTURE");
        let native = project_from("IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE");
        let modules = inspect_project(native.clone()).unwrap();
        let form = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let root = form.design.as_ref().unwrap().as_ref().unwrap();
        let (index, parent) = super::named_site(&root.sites, "MultiPage1").unwrap();
        let page_id = root
            .editable_pages(index)
            .into_iter()
            .find(|(_, name)| *name == "Page2")
            .unwrap()
            .0;
        let page_path = format!("/UserForm1/i{:02}/i{page_id:02}/f", parent.id);
        let page = writer::edit_form_controls(
            native,
            "UserForm1",
            &ControlEdit::AppendInPage {
                multi_page: "MultiPage1".into(),
                page_id,
                control: NewControl::CommandButton,
            },
        )
        .unwrap();
        for (project, form, container, page_id, design_path) in [
            (
                frame,
                "UserForm2",
                "Frame1",
                None,
                "/UserForm2/i04/f".to_owned(),
            ),
            (page, "UserForm1", "MultiPage1", Some(page_id), page_path),
        ] {
            let project = writer::edit_form_controls(
                project,
                form,
                &match page_id {
                    None => ControlEdit::AppendInFrame {
                        frame: container.into(),
                        control: NewControl::TextBox,
                    },
                    Some(page_id) => ControlEdit::AppendInPage {
                        multi_page: container.into(),
                        page_id,
                        control: NewControl::TextBox,
                    },
                },
            )
            .unwrap();
            let mut before = cfb::CompoundFile::open(Cursor::new(project.clone())).unwrap();
            let design_path = Path::new(&design_path);
            let original = read_stream(&mut before, design_path, MAX_PROJECT_BYTES).unwrap();
            let layout = FormDesign::read(original.clone()).unwrap();
            let selected = layout.sites.len() - 1;
            let (earlier, later) = layout.tab_order_neighbors(selected).unwrap();
            let earlier = earlier.unwrap();
            assert!(later.is_none());
            let selected_site = &layout.sites[selected];
            let earlier_site = &layout.sites[earlier];
            let selected_offset = selected_site.tab_index_offset.unwrap();
            let earlier_offset = earlier_site.tab_index_offset.unwrap();
            let result = writer::edit_form_controls(
                project,
                form,
                &ControlEdit::SiteTabOrder {
                    target: ControlTarget::Nested {
                        container: container.into(),
                        page_id,
                        child: selected_site.name.clone(),
                    },
                    direction: TabOrderDirection::Earlier,
                },
            )
            .unwrap();
            let mut after = cfb::CompoundFile::open(Cursor::new(result)).unwrap();
            let mut expected = original;
            expected[selected_offset..selected_offset + 2]
                .copy_from_slice(&earlier_site.tab_index.to_le_bytes());
            expected[earlier_offset..earlier_offset + 2]
                .copy_from_slice(&selected_site.tab_index.to_le_bytes());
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
                let new = read_stream(&mut after, &path, MAX_PROJECT_BYTES).unwrap();
                if path == design_path {
                    assert_eq!(new, expected);
                } else {
                    assert_eq!(
                        new,
                        read_stream(&mut before, &path, MAX_PROJECT_BYTES).unwrap(),
                        "{}",
                        path.display()
                    );
                }
            }
        }
    }

    #[test]
    #[ignore = "requires IBIS_VBA_FRAME_NATIVE_FIXTURE and IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE"]
    fn adds_nested_native_containers_without_replacing_existing_object_streams() {
        use super::super::{MAX_PROJECT_BYTES, inspect_project, read_stream, writer};
        use super::ControlEdit;
        let project_from = |key| {
            let path = std::env::var_os(key).unwrap();
            let book = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
            book.source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap()
        };
        let frame = project_from("IBIS_VBA_FRAME_NATIVE_FIXTURE");
        let page = project_from("IBIS_VBA_MULTIPAGE_NATIVE_FIXTURE");
        let modules = inspect_project(page.clone()).unwrap();
        let module = modules
            .iter()
            .find(|module| module.name == "UserForm1")
            .unwrap();
        let design = module.design.as_ref().unwrap().as_ref().unwrap();
        let (index, _) = super::named_site(&design.sites, "MultiPage1").unwrap();
        let page_id = design
            .editable_pages(index)
            .into_iter()
            .find(|(_, name)| *name == "Page2")
            .unwrap()
            .0;
        for (project, module_name, container_name, page_id, kind, expected_streams) in [
            (frame, "UserForm2", "Frame1", None, NewControl::Frame, 3),
            (
                page,
                "UserForm1",
                "MultiPage1",
                Some(page_id),
                NewControl::MultiPage,
                10,
            ),
        ] {
            let modules = inspect_project(project.clone()).unwrap();
            let module = modules
                .iter()
                .find(|module| module.name == module_name)
                .unwrap();
            let root = module.design.as_ref().unwrap().as_ref().unwrap();
            let (index, parent) = super::named_site(&root.sites, container_name).unwrap();
            let (old_layout, _) = root.nested_layout(index, page_id).unwrap();
            let root_storage = Path::new("/").join(module_name);
            let outer = root_storage.join(format!("i{:02}", parent.id));
            let destination = page_id.map_or(outer.clone(), |id| outer.join(format!("i{id:02}")));
            let edited = writer::edit_form_controls(
                project.clone(),
                module_name,
                &match page_id {
                    None => ControlEdit::AppendInFrame {
                        frame: container_name.into(),
                        control: kind,
                    },
                    Some(page_id) => ControlEdit::AppendInPage {
                        multi_page: container_name.into(),
                        page_id,
                        control: kind,
                    },
                },
            )
            .unwrap();
            let modules = inspect_project(edited.clone()).unwrap();
            let module = modules
                .iter()
                .find(|module| module.name == module_name)
                .unwrap();
            let updated = module.design.as_ref().unwrap().as_ref().unwrap();
            let (layout, objects) = updated.nested_layout(index, page_id).unwrap();
            let child = layout.sites.last().unwrap();
            assert!(!child.streamed);
            assert_eq!(layout.sites.len(), old_layout.sites.len() + 1);
            for (a, b) in old_layout.sites.iter().zip(&layout.sites) {
                assert_eq!(
                    old_layout.bytes[a.record.clone()],
                    layout.bytes[b.record.clone()]
                );
            }
            let runtime = layout.instantiate(container_name, objects).unwrap();
            let added = runtime
                .controls
                .iter()
                .find(|control| control.name == child.name)
                .unwrap();
            if matches!(kind, NewControl::MultiPage) {
                assert!(matches!(added.kind, ControlKind::MultiPage));
                let tabs = added.tabs.as_ref().unwrap();
                assert_eq!(tabs.selected, 0);
                assert_eq!(
                    tabs.items
                        .iter()
                        .map(|tab| tab.name.as_str())
                        .collect::<Vec<_>>(),
                    ["Page1", "Page2"]
                );
            } else {
                assert!(matches!(added.kind, ControlKind::Frame));
                assert_eq!(added.caption, child.name);
            }
            let new_storage = destination.join(format!("i{:02}", child.id));
            let mut before = cfb::CompoundFile::open(Cursor::new(project)).unwrap();
            let mut after = cfb::CompoundFile::open(Cursor::new(edited.clone())).unwrap();
            let paths: Vec<_> = before
                .walk()
                .filter(|entry| entry.is_stream())
                .map(|entry| entry.path().to_owned())
                .collect();
            let additional: Vec<_> = after
                .walk()
                .filter(|entry| entry.is_stream())
                .map(|entry| entry.path().to_owned())
                .filter(|path| !paths.contains(path))
                .collect();
            assert_eq!(additional.len(), expected_streams);
            assert!(additional.iter().all(|path| path.starts_with(&new_storage)));
            for path in paths {
                if ![
                    root_storage.join("f"),
                    outer.join("f"),
                    destination.join("f"),
                ]
                .contains(&path)
                {
                    assert_eq!(
                        read_stream(&mut before, &path, MAX_PROJECT_BYTES).unwrap(),
                        read_stream(&mut after, &path, MAX_PROJECT_BYTES).unwrap(),
                        "{}",
                        path.display(),
                    );
                }
            }
            let next = writer::edit_form_controls(
                edited,
                module_name,
                &ControlEdit::Append(NewControl::Label),
            )
            .unwrap();
            let next = inspect_project(next).unwrap();
            let layout = next
                .iter()
                .find(|item| item.name == module_name)
                .unwrap()
                .design
                .as_ref()
                .unwrap()
                .as_ref()
                .unwrap();
            assert!(layout.sites.last().unwrap().id >= child.id + kind.reserved_site_ids());
        }
    }

    #[test]
    fn appends_mixed_control_records_without_rewriting_original_sites() {
        let mut blank = vec![0, 4, 4, 0];
        blank.extend([0; 14]);
        let tail = [0xe7, 0x31];
        blank.extend(tail);
        let original = FormDesign::read(blank).unwrap();
        let (first, objects) = original
            .append_control(&[], NewControl::CommandButton)
            .unwrap();
        let first = FormDesign::read(first).unwrap();
        let before = &first.bytes[first.site_records.clone()];
        let (second, grown_objects) = first.append_control(&objects, NewControl::Label).unwrap();
        let second = FormDesign::read(second).unwrap();
        assert_eq!(
            second.sites.iter().map(|site| site.id).collect::<Vec<_>>(),
            [1, 2]
        );
        assert_eq!(
            &second.bytes[second.site_records.start..][..before.len()],
            before
        );
        assert_eq!(&second.bytes[second.site_data.end..], &tail);
        assert!(grown_objects.starts_with(&objects));
        let runtime = second.instantiate("UserForm1", &grown_objects).unwrap();
        let label = &runtime.controls[1];
        assert_eq!(
            (label.name.as_str(), label.caption.as_str()),
            ("Label1", "Label1")
        );
        assert!(matches!(label.kind, ControlKind::Label));
        assert!(!label.tab_stop);

        assert!(
            first
                .append_control(&objects[..objects.len() - 1], NewControl::Label)
                .is_err()
        );
        let mut edited = first.bytes.clone();
        edited[first.site_data.start + 8] = 1;
        let nested = FormDesign::read(edited).unwrap();
        assert!(nested.append_control(&objects, NewControl::Label).is_err());

        let mut edited = first.bytes.clone();
        edited[first.depths_end] = 0xa5;
        let with_padding = FormDesign::read(edited).unwrap();
        assert!(
            with_padding
                .append_control(&objects, NewControl::Label)
                .is_ok()
        );

        let mut edited = first.bytes.clone();
        let expanded = (first.site_data.len() - 8 + 1) as u32;
        let size_offset = first.site_data.start + 4;
        edited[size_offset..size_offset + 4].copy_from_slice(&expanded.to_le_bytes());
        edited.insert(first.site_data.end, 0x6f);
        let unknown_site_data = FormDesign::read(edited).unwrap();
        assert!(
            unknown_site_data
                .append_control(&objects, NewControl::Label)
                .is_err()
        );
    }

    #[test]
    fn materializes_default_site_flags_and_restores_the_original_record() {
        use super::SiteFlag::{TabStop, Visible};
        let mut blank = vec![0, 4, 4, 0];
        blank.extend([0; 14]);
        let design = FormDesign::read(blank).unwrap();
        let (bytes, objects) = design.append_control(&[], NewControl::TextBox).unwrap();
        let design = FormDesign::read(bytes).unwrap();
        let (mut bytes, objects) = design.append_control(&objects, NewControl::Label).unwrap();
        let design = FormDesign::read(bytes.clone()).unwrap();
        let site = &design.sites[0];
        let mask_offset = site.record.start + 4;
        let mask = u32::from_le_bytes(bytes[mask_offset..mask_offset + 4].try_into().unwrap());
        let flags_offset = mask_offset + 4 + 4 * (mask & 0x0f).count_ones() as usize;
        bytes[mask_offset..mask_offset + 4]
            .copy_from_slice(&(mask & !super::SITE_FLAGS_PRESENT).to_le_bytes());
        let cb = (site.record.len() - 8) as u16;
        bytes[site.record.start + 2..site.record.start + 4].copy_from_slice(&cb.to_le_bytes());
        let site_data_length = (design.site_data.len() - 12) as u32;
        bytes[design.site_data.start + 4..design.site_data.start + 8]
            .copy_from_slice(&site_data_length.to_le_bytes());
        bytes.drain(flags_offset..flags_offset + 4);

        let mut design = FormDesign::read(bytes.clone()).unwrap();
        assert_eq!(design.site_flag(0, Visible), Some(true));
        assert_eq!(design.site_flag(0, TabStop), Some(true));
        assert_eq!(design.site_flag(1, TabStop), None);
        design.set_site_flag(0, Visible, true).unwrap();
        assert!(!design.changed);
        design.set_site_flag(0, Visible, false).unwrap();
        assert_eq!(design.bytes.len(), bytes.len() + 4);
        design.set_site_flag(0, TabStop, false).unwrap();
        assert_eq!(
            &design.bytes[flags_offset..flags_offset + 4],
            &0x30u32.to_le_bytes()
        );
        let preview = design.instantiate("UserForm1", &objects).unwrap();
        assert!(!preview.controls[0].visible && !preview.controls[0].tab_stop);
        assert!(preview.controls[1].visible);
        assert!(design.set_site_flag(1, TabStop, true).is_err());
        design.set_site_flag(0, Visible, true).unwrap();
        design.set_site_flag(0, TabStop, true).unwrap();
        assert_eq!(design.bytes, bytes);
        design.set_site_flag(1, Visible, false).unwrap();
        assert!(!design.instantiate("UserForm1", &objects).unwrap().controls[1].visible);
    }

    #[test]
    #[ignore = "requires an Excel-authored UserForm with a TextBox"]
    fn saves_site_visibility_and_tab_stop_in_an_excel_form_copy() {
        use super::super::{
            MAX_PROJECT_BYTES, ModuleKind, ProjectCopyEdit, inspect_project, save_project_copy,
        };
        use super::SiteFlag::{TabStop, Visible};
        let workbook = ibis_formats::open(std::fs::read(excel_form_fixture()).unwrap()).unwrap();
        let read_modules = |source: &ibis_formats::Source| {
            inspect_project(
                source
                    .workbook_vba_project(MAX_PROJECT_BYTES)
                    .unwrap()
                    .unwrap(),
            )
            .unwrap()
        };
        let mut original = read_modules(&workbook.source);
        let module = original
            .iter_mut()
            .find(|module| module.kind == ModuleKind::Form)
            .unwrap();
        let design = module.design.as_mut().unwrap().as_mut().unwrap();
        let index = design
            .sites
            .iter()
            .position(|site| site.kind == 23)
            .unwrap();
        let original_bytes = design.bytes.clone();
        let old_records = design
            .sites
            .iter()
            .map(|site| site.record.clone())
            .collect::<Vec<_>>();
        design.set_site_flag(index, Visible, false).unwrap();
        design.set_site_flag(index, TabStop, false).unwrap();
        let output = tempfile::tempdir().unwrap();
        let path = output.path().join("ControlFlagsCopy.xlsm");
        save_project_copy(
            &workbook.source,
            &workbook.presentation,
            &[],
            &[(module.name.clone(), design.bytes.clone())],
            &path,
            ProjectCopyEdit::Existing,
        )
        .unwrap();
        let copy = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let after = read_modules(&copy.source);
        let edited = after
            .iter()
            .find(|candidate| candidate.name == module.name)
            .unwrap();
        let new_design = edited.design.as_ref().unwrap().as_ref().unwrap();
        let new_objects = edited.form_objects.as_deref().unwrap();
        assert_eq!(edited.form_objects, module.form_objects);
        let preview = new_design.instantiate(&edited.name, new_objects).unwrap();
        let control = preview
            .controls
            .iter()
            .find(|control| control.name == new_design.sites[index].name)
            .unwrap();
        assert!(!control.visible && !control.tab_stop);
        for (position, (old, new)) in old_records.iter().zip(&new_design.sites).enumerate() {
            if position != index {
                assert_eq!(
                    &original_bytes[old.clone()],
                    &new_design.bytes[new.record.clone()]
                );
            }
        }
        assert_eq!(original.len(), after.len());
        for (old, new) in original.iter().zip(&after) {
            assert_eq!((&old.name, &old.source), (&new.name, &new.source));
        }
    }

    #[test]
    fn changes_tab_order_without_reordering_or_rewriting_the_site_records() {
        use super::TabOrderDirection::{Earlier, Later};
        let mut blank = vec![0, 4, 4, 0];
        blank.extend([0; 14]);
        let mut design = FormDesign::read(blank).unwrap();
        let mut objects = Vec::new();
        for kind in [
            NewControl::TextBox,
            NewControl::Label,
            NewControl::CommandButton,
        ] {
            let (bytes, appended) = design.append_control(&objects, kind).unwrap();
            design = FormDesign::read(bytes).unwrap();
            objects = appended;
        }
        let offsets = design
            .sites
            .iter()
            .map(|site| site.tab_index_offset.unwrap())
            .collect::<Vec<_>>();
        let mut bytes = design.bytes;
        for (offset, index) in offsets.iter().zip([0i16, 3, 7]) {
            bytes[*offset..*offset + 2].copy_from_slice(&index.to_le_bytes());
        }
        let mut design = FormDesign::read(bytes.clone()).unwrap();
        assert_eq!(design.tab_order_state(0), Some((0, false, true)));
        assert!(design.move_tab_order(0, Earlier).is_err());
        assert!(!design.changed);
        design.move_tab_order(2, Earlier).unwrap();
        assert!(design.changed);
        assert_eq!(design.tab_order_state(2), Some((3, true, true)));
        let obj = design.instantiate("UserForm1", &objects).unwrap();
        assert_eq!(
            obj.controls
                .iter()
                .map(|control| (control.name.as_str(), control.tab_index, control.tab_stop))
                .collect::<Vec<_>>(),
            [
                ("TextBox1", 0, true),
                ("Label1", 7, false),
                ("CommandButton1", 3, true)
            ]
        );
        assert_eq!(design.bytes.len(), bytes.len());
        for (index, (before, after)) in bytes.iter().zip(&design.bytes).enumerate() {
            if !(offsets[1]..offsets[1] + 2).contains(&index)
                && !(offsets[2]..offsets[2] + 2).contains(&index)
            {
                assert_eq!(before, after);
            }
        }
        design.move_tab_order(2, Later).unwrap();
        assert_eq!(design.bytes, bytes);

        bytes[offsets[0]..offsets[0] + 2].copy_from_slice(&3i16.to_le_bytes());
        let mut duplicate = FormDesign::read(bytes.clone()).unwrap();
        assert_eq!(duplicate.tab_order_state(0), None);
        assert!(duplicate.move_tab_order(0, Later).is_err());
        assert_eq!(duplicate.bytes, bytes);
        duplicate.sites[1].depth = 1;
        assert!(duplicate.move_tab_order(2, Earlier).is_err());
    }

    #[test]
    #[ignore = "requires an Excel-authored UserForm with two writable tab indexes"]
    fn saves_tab_order_changes_to_a_copy_of_an_excel_form() {
        use super::super::{
            MAX_PROJECT_BYTES, ModuleKind, ProjectCopyEdit, inspect_project, save_project_copy,
        };
        let path = std::env::var_os("IBIS_VBA_FORM_FIXTURE").unwrap();
        let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let read_modules = |source: &ibis_formats::Source| {
            inspect_project(
                source
                    .workbook_vba_project(MAX_PROJECT_BYTES)
                    .unwrap()
                    .unwrap(),
            )
            .unwrap()
        };
        let mut original = read_modules(&workbook.source);
        let module = original
            .iter_mut()
            .find(|module| module.kind == ModuleKind::Form)
            .unwrap();
        let design = module.design.as_mut().unwrap().as_mut().unwrap();
        let (index, neighbor) = (0..design.sites.len())
            .find_map(|index| {
                design
                    .tab_order_neighbors(index)?
                    .1
                    .map(|neighbor| (index, neighbor))
            })
            .unwrap();
        let expected = design.sites[neighbor].tab_index;
        let original_index = design.sites[index].tab_index;
        let old_bytes = design.bytes.clone();
        let offsets = [
            design.sites[index].tab_index_offset.unwrap(),
            design.sites[neighbor].tab_index_offset.unwrap(),
        ];
        design
            .move_tab_order(index, super::TabOrderDirection::Later)
            .unwrap();
        let output = tempfile::tempdir().unwrap();
        let path = output.path().join("TabOrderCopy.xlsm");
        save_project_copy(
            &workbook.source,
            &workbook.presentation,
            &[],
            &[(module.name.clone(), design.bytes.clone())],
            &path,
            ProjectCopyEdit::Existing,
        )
        .unwrap();
        let copy = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let after = read_modules(&copy.source);
        let edited = after
            .iter()
            .find(|candidate| candidate.name == module.name)
            .unwrap();
        let model = edited.design.as_ref().unwrap().as_ref().unwrap();
        assert_eq!(
            (
                model.sites[index].tab_index,
                model.sites[neighbor].tab_index
            ),
            (expected, original_index)
        );
        assert_eq!(edited.form_objects, module.form_objects);
        let mut bytes = model.bytes.clone();
        for offset in offsets {
            bytes[offset..offset + 2].copy_from_slice(&old_bytes[offset..offset + 2]);
        }
        assert_eq!(bytes, old_bytes);
        for (a, b) in original.iter().zip(&after) {
            assert_eq!((&a.name, &a.source), (&b.name, &b.source));
        }
    }

    #[test]
    fn resizes_supported_controls_by_touching_only_the_size_bytes() {
        let mut blank = vec![0, 4, 4, 0];
        blank.extend([0; 14]);
        let mut design = FormDesign::read(blank).unwrap();
        let mut objects = Vec::new();
        for kind in [
            NewControl::Label,
            NewControl::CommandButton,
            NewControl::TextBox,
            NewControl::ComboBox,
            NewControl::ListBox,
            NewControl::SpinButton,
            NewControl::ScrollBar,
            NewControl::TabStrip,
        ] {
            let (bytes, appended) = design.append_control(&objects, kind).unwrap();
            design = FormDesign::read(bytes).unwrap();
            objects = appended;
        }
        for (index, (name, width, height)) in [
            ("Label1", 72., 18.),
            ("CommandButton1", 72., 18.),
            ("TextBox1", 72., 18.),
            ("ComboBox1", 72., 18.),
            ("ListBox1", 72., 54.),
            ("SpinButton1", 18., 36.),
            ("ScrollBar1", 18., 72.),
            ("TabStrip1", 144., 90.),
        ]
        .into_iter()
        .enumerate()
        {
            let range = design.control_size_range(&objects, index).unwrap();
            let edited = design.set_control_size(&objects, name, 162., 36.).unwrap();
            assert_eq!(design.control_size(&edited, index).unwrap(), (162., 36.));
            assert_eq!(&edited[..range.start], &objects[..range.start]);
            assert_eq!(&edited[range.end..], &objects[range.end..]);
            assert_eq!(edited.len(), objects.len());
            assert_eq!(
                design
                    .set_control_size(&objects, name, width, height)
                    .unwrap(),
                objects
            );
        }
        for (width, height) in [(0., 18.), (72., f64::NAN), (72., -1.), (28_500., 18.)] {
            assert!(
                design
                    .set_control_size(&objects, "Label1", width, height)
                    .is_err()
            );
        }
        assert!(
            design
                .set_control_size(&objects, "Missing", 72., 18.)
                .is_err()
        );
        assert!(
            design
                .set_control_size(&objects[..objects.len() - 1], "Label1", 72., 18.)
                .is_err()
        );
        let mut no_size = objects.clone();
        no_size[4] &= !(1 << 5);
        assert!(
            design
                .set_control_size(&no_size, "Label1", 72., 18.)
                .is_err()
        );
        let text_box = design.streamed_object(&objects, 2).unwrap();
        no_size[text_box.start + 5] &= !1; // MorphData fSize is bit 8.
        assert!(
            design
                .set_control_size(&no_size, "TextBox1", 72., 18.)
                .is_err()
        );
    }

    #[test]
    #[ignore = "requires an Excel-authored UserForm with a Label, CommandButton and TextBox"]
    fn resizes_excel_form_controls_without_changing_other_stream_bytes() {
        resizes_excel_form_control_kinds(&excel_form_fixture(), &[17, 21, 23]);
    }

    fn excel_form_fixture() -> std::path::PathBuf {
        std::env::var_os("IBIS_VBA_FORM_FIXTURE").unwrap().into()
    }

    fn resizes_excel_form_control_kinds(path: &Path, kinds: &[u16]) {
        use super::super::{
            MAX_PROJECT_BYTES, ModuleKind, ProjectCopyEdit, inspect_project, save_project_copy,
        };
        let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let modules = |source: &ibis_formats::Source| {
            inspect_project(
                source
                    .workbook_vba_project(MAX_PROJECT_BYTES)
                    .unwrap()
                    .unwrap(),
            )
            .unwrap()
        };
        let original = modules(&workbook.source);
        let form = original
            .iter()
            .find(|module| module.kind == ModuleKind::Form)
            .unwrap();
        let design = form.design.as_ref().unwrap().as_ref().unwrap();
        let objects = form.form_objects.as_deref().unwrap();
        let output = tempfile::tempdir().unwrap();
        for &kind in kinds {
            let index = design
                .sites
                .iter()
                .position(|site| site.kind == kind)
                .unwrap();
            let site = &design.sites[index];
            let path = output.path().join(format!("Resized{kind}.xlsm"));
            save_project_copy(
                &workbook.source,
                &workbook.presentation,
                &[],
                &[],
                &path,
                ProjectCopyEdit::EditFormControls(
                    form.name.clone(),
                    super::ControlEdit::Resize {
                        site: site.name.clone(),
                        width: 144.,
                        height: 36.,
                    },
                ),
            )
            .unwrap();
            let copy = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
            let edited = modules(&copy.source);
            assert_eq!(original.len(), edited.len());
            for (before, after) in original.iter().zip(&edited) {
                assert_eq!((&before.name, &before.source), (&after.name, &after.source));
            }
            let after = edited
                .iter()
                .find(|module| module.name == form.name)
                .unwrap();
            let new_design = after.design.as_ref().unwrap().as_ref().unwrap();
            let new_objects = after.form_objects.as_deref().unwrap();
            assert_eq!(design.bytes, new_design.bytes);
            assert_eq!(
                new_design.control_size(new_objects, index).unwrap(),
                (144., 36.)
            );
            let preview = new_design.instantiate(&after.name, new_objects).unwrap();
            let control = preview
                .controls
                .iter()
                .find(|control| control.name == site.name)
                .unwrap();
            assert_eq!((control.width, control.height), (144., 36.));
            let range = design.control_size_range(objects, index).unwrap();
            assert_eq!(&objects[..range.start], &new_objects[..range.start]);
            assert_eq!(&objects[range.end..], &new_objects[range.end..]);
        }
    }

    #[test]
    fn edits_a_styled_option_button_without_changing_value_or_group() {
        let mut blank = vec![0, 4, 4, 0];
        blank.extend([0; 14]);
        let design = FormDesign::read(blank).unwrap();
        let (mut bytes, generated) = design
            .append_control(&[], NewControl::OptionButton)
            .unwrap();
        let design = FormDesign::read(bytes.clone()).unwrap();
        let (_, size_offset) = design.text_control_object(&generated, 0).unwrap();
        let mask =
            (1u64 << 32) | (1 << 31) | (1 << 23) | (1 << 22) | (1 << 8) | (1 << 6) | (1 << 2);
        let mut body = mask.to_le_bytes().to_vec();
        body.extend(0x0000_00ffu32.to_le_bytes()); // Nondefault ForeColor.
        body.extend([5, 0x6f, 0, 0]); // Style and data padding.
        for length in [2u32, 0x8000_0003, 0x8000_0005] {
            body.extend(length.to_le_bytes());
        }
        body.extend(super::encode_size(72., 18.).unwrap());
        body.extend([b'1', 0, 0, 0]); // An uncompressed Unicode selected value.
        body.extend(b"Old\0");
        body.extend(b"Group\0\0\0");
        let mut objects = super::persisted_record(0x0200, &body).unwrap();
        objects.extend([0, 2, 4, 0, 0, 0, 0, 0]); // TextProps.
        bytes[size_offset..size_offset + 4].copy_from_slice(&(objects.len() as u32).to_le_bytes());
        let design = FormDesign::read(bytes).unwrap();
        let original = super::read_control_text_layout(&objects, 27).unwrap();
        assert_eq!(original.text, "Old");
        let (bytes, long) = design
            .set_control_text(&objects, "OptionButton1", "新しい項目 ç")
            .unwrap();
        let design = FormDesign::read(bytes).unwrap();
        let changed = super::read_control_text_layout(&long, 27).unwrap();
        assert_eq!(changed.text, "新しい項目 ç");
        assert_eq!(
            &long[8..changed.length_offset],
            &objects[8..original.length_offset]
        );
        assert_eq!(
            &long[changed.length_offset + 4..changed.bytes.start],
            &objects[original.length_offset + 4..original.bytes.start]
        );
        assert_eq!(&long[changed.bytes.end..], &objects[original.bytes.end..]);
        let (bytes, cleared) = design.set_control_text(&long, "OptionButton1", "").unwrap();
        let design = FormDesign::read(bytes).unwrap();
        let cleared_layout = super::read_control_text_layout(&cleared, 27).unwrap();
        assert_eq!(cleared_layout.mask & cleared_layout.text_bit, 0);
        let (bytes, restored) = design
            .set_control_text(&cleared, "OptionButton1", "New")
            .unwrap();
        let design = FormDesign::read(bytes).unwrap();
        let resized = design
            .set_control_size(&restored, "OptionButton1", 144., 36.)
            .unwrap();
        let preview = design.instantiate("UserForm1", &resized).unwrap();
        let control = &preview.controls[0];
        assert_eq!(
            (&*control.caption, &*control.value, &*control.group),
            ("New", "1", "Group")
        );
        assert_eq!((control.width, control.height), (144., 36.));
    }

    #[test]
    fn edits_and_clears_text_box_value_without_changing_surrounding_records() {
        let mut blank = vec![0, 4, 4, 0];
        blank.extend([0; 14]);
        let mut design = FormDesign::read(blank).unwrap();
        let mut objects = Vec::new();
        for kind in [
            NewControl::Label,
            NewControl::TextBox,
            NewControl::CommandButton,
        ] {
            let (bytes, appended) = design.append_control(&objects, kind).unwrap();
            design = FormDesign::read(bytes).unwrap();
            objects = appended;
        }
        let (a, _) = design.text_control_object(&objects, 1).unwrap();
        let before = super::read_control_text_layout(&objects[a.clone()], 23).unwrap();
        assert_eq!(before.mask & before.text_bit, 0);
        let value = "明細 🙂\r\nText";
        let (bytes, changed) = design
            .set_control_text(&objects, "TextBox1", value)
            .unwrap();
        let changed_design = FormDesign::read(bytes).unwrap();
        let (b, _) = changed_design.text_control_object(&changed, 1).unwrap();
        let after = super::read_control_text_layout(&changed[b.clone()], 23).unwrap();
        assert_eq!(after.text, value);
        assert_ne!(after.mask & after.text_bit, 0);
        assert_eq!(&objects[..a.start], &changed[..b.start]);
        assert_eq!(
            &objects[a.start + before.bytes.end..],
            &changed[b.start + after.bytes.end..]
        );
        let preview = changed_design.instantiate("UserForm1", &changed).unwrap();
        assert_eq!(preview.controls[1].value, value);
        assert!(preview.controls[1].caption.is_empty());
        let (empty_f, empty_o) = changed_design
            .set_control_text(&changed, "TextBox1", "")
            .unwrap();
        assert_eq!(empty_f, design.bytes);
        assert_eq!(empty_o, objects);
        assert!(
            design
                .set_control_text(&objects, "TextBox1", "NUL\0")
                .is_err()
        );
    }

    #[test]
    fn vba_designer_text_alignment_preserves_other_control_and_font_data() {
        use crate::vba_host::FormTextAlign;

        let mut blank = vec![0, 4, 4, 0];
        blank.extend([0; 14]);
        let design = FormDesign::read(blank).unwrap();
        let (bytes, objects) = design.append_control(&[], NewControl::Label).unwrap();
        let design = FormDesign::read(bytes).unwrap();
        let (bytes, objects) = design.append_control(&objects, NewControl::TextBox).unwrap();
        let design = FormDesign::read(bytes).unwrap();
        let target = super::ControlTarget::Root(design.sites[0].name.clone());
        let untouched = design.streamed_object(&objects, 1).unwrap();

        let centered = design.edit_text_alignment(&objects, &target, FormTextAlign::Center).unwrap();
        let centered_design = FormDesign::read(centered.design).unwrap();
        let label = centered_design.streamed_object(&centered.objects, 0).unwrap();
        let input = centered_design.streamed_object(&centered.objects, 1).unwrap();
        assert_eq!(centered.objects[input], objects[untouched]);
        assert_eq!(centered_design.control_text_alignment(&centered.objects, 0), Some(FormTextAlign::Center));

        let center = centered.objects[label].to_vec();
        let right = super::write_control_text_alignment(&center, 21, FormTextAlign::Right).unwrap();
        assert_eq!(center.len(), right.len());
        assert_eq!(center.iter().zip(&right).filter(|(old, new)| old != new).count(), 1);
        assert_eq!(super::read_control_text_alignment(&right, 21), Ok(FormTextAlign::Right));
    }

    #[test]
    fn vba_choice_accelerator_round_trips_with_a_following_text_box() {
        for kind in [NewControl::CheckBox, NewControl::OptionButton, NewControl::ToggleButton] {
            let mut blank = vec![0, 4, 4, 0];
            blank.extend([0; 14]);
            let (bytes, objects) = FormDesign::read(blank).unwrap().append_control(&[], kind).unwrap();
            let (bytes, objects) = FormDesign::read(bytes).unwrap()
                .append_control(&objects, NewControl::TextBox).unwrap();
            let design = FormDesign::read(bytes).unwrap();
            let target = super::ControlTarget::Root(design.sites[0].name.clone());
            let change = design.edit_accelerator(&objects, &target, 0x00c9).unwrap();
            let edited = FormDesign::read(change.design).unwrap();
            let model = edited.instantiate("Probe", &change.objects).unwrap();
            assert_eq!(model.controls[0].editing.accelerator, 0x00c9);
            assert_eq!(model.controls[1].name, "TextBox1");
            let removed = edited.edit_accelerator(&change.objects, &target, 0).unwrap();
            assert_eq!(removed.objects, objects);
            assert_eq!(removed.design, design.bytes);
        }
    }

    #[test]
    fn vba_caption_accelerator_preserves_neighboring_controls_and_round_trips() {
        let mut blank = vec![0, 4, 4, 0];
        blank.extend([0; 14]);
        let design = FormDesign::read(blank).unwrap();
        let (bytes, objects) = design.append_control(&[], NewControl::Label).unwrap();
        let design = FormDesign::read(bytes).unwrap();
        let (bytes, objects) = design.append_control(&objects, NewControl::CommandButton).unwrap();
        let design = FormDesign::read(bytes).unwrap();
        for index in [0, 1] {
            let target = super::ControlTarget::Root(design.sites[index].name.clone());
            let untouched = design.streamed_object(&objects, 1 - index).unwrap();
            let change = design.edit_accelerator(&objects, &target, 0x00c9).unwrap();
            let edited = FormDesign::read(change.design).unwrap();
            let sibling = edited.streamed_object(&change.objects, 1 - index).unwrap();
            assert_eq!(change.objects[sibling], objects[untouched]);
            let instance = edited.instantiate("Probe", &change.objects).unwrap();
            assert_eq!(instance.controls[index].editing.accelerator, 0x00c9);
            let replaced = edited.edit_accelerator(&change.objects, &target, 0x00e9).unwrap();
            assert_eq!(replaced.objects.len(), change.objects.len());
            assert_eq!(
                replaced.objects.iter().zip(&change.objects).filter(|(a, b)| a != b).count(),
                1
            );
            let replaced_design = FormDesign::read(replaced.design).unwrap();
            assert_eq!(replaced_design.control_accelerator(&replaced.objects, index), Some(0x00e9));
            let removed = replaced_design.edit_accelerator(&replaced.objects, &target, 0).unwrap();
            assert_eq!(removed.design, design.bytes);
            assert_eq!(removed.objects, objects);
        }
    }

    #[test]
    fn vba_caption_accelerator_project_writer_updates_only_the_target_page() {
        use super::super::{inspect_project, writer};
        use super::{ControlEdit, ControlTarget};

        let source = "Sub Main()\nDebug.Print 42\nEnd Sub";
        let project = writer::create_workbook_project(source, "ThisWorkbook", &[])
            .and_then(writer::append_blank_form)
            .unwrap();
        let edit = |bytes, action| writer::edit_form_controls(bytes, "UserForm1", &action).unwrap();
        let project = edit(project, ControlEdit::Append(NewControl::MultiPage));
        let form = |bytes| {
            inspect_project(bytes).unwrap().into_iter().find(|module| module.name == "UserForm1").unwrap()
        };
        let layout = form(project.clone()).design.unwrap().unwrap();
        let (container, _) = super::named_site(&layout.sites, "MultiPage1").unwrap();
        let page_id = layout.editable_pages(container).first().unwrap().0;
        let project = edit(project, ControlEdit::AppendInPage {
            multi_page: "MultiPage1".into(),
            page_id,
            control: NewControl::CommandButton,
        });
        let prior = form(project.clone());
        let project = edit(project, ControlEdit::Accelerator {
            target: ControlTarget::Nested {
                container: "MultiPage1".into(),
                page_id: Some(page_id),
                child: "CommandButton1".into(),
            },
            key: u16::from(b'C'),
        });
        let modules = inspect_project(project.clone()).unwrap();
        assert!(modules.iter().any(|module| module.source.contains("Debug.Print 42")));
        let saved = form(project);
        assert_eq!(prior.form_objects, saved.form_objects);
        let model = saved.design.unwrap().unwrap().instantiate("UserForm1", &saved.form_objects.unwrap()).unwrap();
        assert_eq!(model.controls.iter().filter(|control| control.kind == ControlKind::Page).count(), 2);
        let button = model.controls.iter().find(|control| control.name == "CommandButton1").unwrap();
        assert_eq!(button.editing.accelerator, u16::from(b'C'));
    }

    #[test]
    fn vba_label_and_command_word_wrap_round_trip_without_changing_other_control_bytes() {
        let mut blank = vec![0, 4, 4, 0];
        blank.extend([0; 14]);
        let design = FormDesign::read(blank).unwrap();
        let (bytes, objects) = design.append_control(&[], NewControl::Label).unwrap();
        let design = FormDesign::read(bytes).unwrap();
        let (bytes, objects) = design.append_control(&objects, NewControl::CommandButton).unwrap();
        let design = FormDesign::read(bytes).unwrap();
        for (index, enabled) in [(0, false), (1, true)] {
            let site = &design.sites[index];
            let target = super::ControlTarget::Root(site.name.clone());
            let expected_wrap = !enabled;
            assert_eq!(design.control_caption_wrap(&objects, index), Some(expected_wrap));
            let untouched = design.streamed_object(&objects, 1 - index).unwrap();
            let change = design.edit_caption_wrap(&objects, &target, enabled).unwrap();
            let edited = FormDesign::read(change.design).unwrap();
            assert_eq!(edited.control_caption_wrap(&change.objects, index), Some(enabled));
            let untouched_after = edited.streamed_object(&change.objects, 1 - index).unwrap();
            assert_eq!(change.objects[untouched_after], objects[untouched]);
            let instance = edited.instantiate("Probe", &change.objects).unwrap();
            assert_eq!(instance.controls[index].editing.caption_wrap, Some(enabled));
            let restored = edited.edit_caption_wrap(&change.objects, &target, expected_wrap).unwrap();
            assert_eq!(restored.design, design.bytes);
            assert_eq!(restored.objects, objects);
        }
    }

    #[test]
    fn edits_label_caption_without_changing_the_size_or_text_properties() {
        let mut blank = vec![0, 4, 4, 0];
        blank.extend([0; 14]);
        let design = FormDesign::read(blank).unwrap();
        let (design, objects) = design.append_control(&[], NewControl::Label).unwrap();
        let design = FormDesign::read(design).unwrap();
        let (design, objects) = design
            .append_control(&objects, NewControl::TextBox)
            .unwrap();
        let design = FormDesign::read(design).unwrap();
        let (old_range, offset) = design.text_control_object(&objects, 0).unwrap();
        let old = super::read_control_text_layout(&objects[old_range.clone()], 21).unwrap();
        let (bytes, edited_objects) = design
            .set_control_text(&objects, "Label1", "請求 🙂")
            .unwrap();
        assert_eq!(
            (&bytes[..offset], &bytes[offset + 4..]),
            (&design.bytes[..offset], &design.bytes[offset + 4..])
        );
        let edited = FormDesign::read(bytes).unwrap();
        let (changed_range, _) = edited.text_control_object(&edited_objects, 0).unwrap();
        let label = &edited_objects[changed_range.clone()];
        let changed = super::read_control_text_layout(label, 21).unwrap();
        assert_eq!(changed.text, "請求 🙂");
        assert_eq!(
            &label[changed.bytes.end..],
            &objects[old.bytes.end..old_range.end]
        );
        assert_eq!(
            &edited_objects[changed_range.end..],
            &objects[old_range.end..]
        );
        assert!(
            design
                .set_control_text(&objects, "Missing", "invalid")
                .is_err()
        );
        assert!(
            design
                .set_control_text(&objects, "Label1", "NUL\0")
                .is_err()
        );
        let (without, empty_objects) = edited
            .set_control_text(&edited_objects, "Label1", "")
            .unwrap();
        let without = FormDesign::read(without).unwrap();
        let (missing_range, _) = without.text_control_object(&empty_objects, 0).unwrap();
        assert_eq!(
            super::read_control_text_layout(&empty_objects[missing_range], 21)
                .unwrap()
                .mask
                & super::CONTROL_CAPTION,
            0
        );
        let (restored, restored_objects) = without
            .set_control_text(&empty_objects, "Label1", "Updated")
            .unwrap();
        let restored = FormDesign::read(restored).unwrap();
        assert_eq!(
            restored.control_text(&restored_objects, 0).unwrap(),
            "Updated"
        );
        assert_eq!(restored.position(0), design.position(0));
    }

    #[test]
    #[ignore = "requires an Excel-authored UserForm with a Label"]
    fn edits_an_excel_label_caption_and_preserves_its_font_stream_bytes() {
        edits_excel_control_text_and_preserves_its_font_stream_bytes(&excel_form_fixture(), 21);
    }

    #[test]
    #[ignore = "requires an Excel-authored UserForm with a CommandButton"]
    fn edits_an_excel_command_button_caption_and_preserves_its_font_stream_bytes() {
        edits_excel_control_text_and_preserves_its_font_stream_bytes(&excel_form_fixture(), 17);
    }

    #[test]
    #[ignore = "requires an Excel-authored UserForm with a TextBox"]
    fn edits_an_excel_text_box_value_and_preserves_its_font_stream_bytes() {
        edits_excel_control_text_and_preserves_its_font_stream_bytes(&excel_form_fixture(), 23);
    }

    #[test]
    #[ignore = "requires an Excel-derived UserForm with a CheckBox, OptionButton or ToggleButton"]
    fn edits_excel_derived_choice_control_caption_and_size() {
        use super::super::{MAX_PROJECT_BYTES, ModuleKind, inspect_project};
        let path = std::env::var_os("IBIS_VBA_CHOICE_FORM_FIXTURE")
            .map(std::path::PathBuf::from)
            .unwrap_or_else(excel_form_fixture);
        let workbook = ibis_formats::open(std::fs::read(&path).unwrap()).unwrap();
        let bytes = workbook
            .source
            .workbook_vba_project(MAX_PROJECT_BYTES)
            .unwrap()
            .unwrap();
        let modules = inspect_project(bytes).unwrap();
        let form = modules
            .iter()
            .find(|module| module.kind == ModuleKind::Form)
            .unwrap();
        let design = form.design.as_ref().unwrap().as_ref().unwrap();
        let kind = design
            .sites
            .iter()
            .find(|site| matches!(site.kind, 26..=28))
            .expect("IBIS_VBA_CHOICE_FORM_FIXTURE must contain a CheckBox, OptionButton or ToggleButton")
            .kind;
        edits_excel_control_text_and_preserves_its_font_stream_bytes(&path, kind);
        resizes_excel_form_control_kinds(&path, &[kind]);
    }

    fn edits_excel_control_text_and_preserves_its_font_stream_bytes(path: &Path, kind: u16) {
        use super::super::{
            MAX_PROJECT_BYTES, ModuleKind, ProjectCopyEdit, inspect_project, save_project_copy,
        };
        let workbook = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let project_bytes = |source: &ibis_formats::Source| {
            source
                .workbook_vba_project(MAX_PROJECT_BYTES)
                .unwrap()
                .unwrap()
        };
        let before = inspect_project(project_bytes(&workbook.source)).unwrap();
        let module = before
            .iter()
            .find(|module| module.kind == ModuleKind::Form)
            .unwrap();
        let old = module.design.as_ref().unwrap().as_ref().unwrap();
        let old_objects = module.form_objects.as_deref().unwrap();
        let index = old.sites.iter().position(|site| site.kind == kind).unwrap();
        let name = &old.sites[index].name;
        let text = "更新された表示文字列";
        let output = tempfile::tempdir().unwrap();
        let path = output.path().join("ControlCaptionCopy.xlsm");
        save_project_copy(
            &workbook.source,
            &workbook.presentation,
            &[],
            &[],
            &path,
            ProjectCopyEdit::EditFormControls(
                module.name.clone(),
                super::ControlEdit::Text {
                    site: name.clone(),
                    text: text.into(),
                },
            ),
        )
        .unwrap();
        let copy = ibis_formats::open(std::fs::read(path).unwrap()).unwrap();
        let after = inspect_project(project_bytes(&copy.source)).unwrap();
        assert_eq!(before.len(), after.len());
        for (a, b) in before.iter().zip(&after) {
            assert_eq!((&a.name, &a.source), (&b.name, &b.source));
        }
        let module = after
            .iter()
            .find(|candidate| candidate.name == module.name)
            .unwrap();
        let new = module.design.as_ref().unwrap().as_ref().unwrap();
        let new_objects = module.form_objects.as_deref().unwrap();
        let (a, _) = old.text_control_object(old_objects, index).unwrap();
        let (b, _) = new.text_control_object(new_objects, index).unwrap();
        let old_caption = super::read_control_text_layout(&old_objects[a.clone()], kind).unwrap();
        let new_caption = super::read_control_text_layout(&new_objects[b.clone()], kind).unwrap();
        assert_eq!(new_caption.text, text);
        let preview = new.instantiate(&module.name, new_objects).unwrap();
        let control = preview
            .controls
            .iter()
            .find(|control| &control.name == name)
            .unwrap();
        assert_eq!(
            if kind == 23 {
                &control.value
            } else {
                &control.caption
            },
            text
        );
        assert_eq!(&old_objects[..a.start], &new_objects[..b.start]);
        assert_eq!(
            &old_objects[a.start + old_caption.bytes.end..],
            &new_objects[b.start + new_caption.bytes.end..]
        );
    }

    #[test]
    fn removes_one_control_from_a_packed_depth_run_and_preserves_survivors() {
        let mut blank = vec![0, 4, 4, 0];
        blank.extend([0; 14]);
        let tail = [0xe7, 0x31];
        blank.extend(tail);
        let mut design = FormDesign::read(blank).unwrap();
        let mut objects = Vec::new();
        for kind in [
            NewControl::CommandButton,
            NewControl::Label,
            NewControl::CommandButton,
        ] {
            let (form, new_objects) = design.append_control(&objects, kind).unwrap();
            design = FormDesign::read(form).unwrap();
            objects = new_objects;
        }
        let depths = design.site_data.start + 8..design.site_records.start;
        let mut packed = design.bytes.clone();
        let size = (design.site_data.len() - 8 - depths.len() + 4) as u32;
        packed[design.site_data.start + 4..design.site_data.start + 8]
            .copy_from_slice(&size.to_le_bytes());
        packed.splice(depths, [0, 0x83, 1, 0x6f]);
        let mut original = FormDesign::read(packed).unwrap();
        let (appended, appended_objects) = original
            .append_control(&objects, NewControl::Label)
            .unwrap();
        let appended = FormDesign::read(appended).unwrap();
        assert_eq!(
            &appended.bytes[appended.site_data.start + 8..appended.site_records.start],
            &[0, 0x84, 1, 0x6f]
        );
        assert_eq!(
            &appended.bytes[appended.site_records.start..appended.sites[3].record.start],
            &original.bytes[original.site_records.clone()]
        );
        assert!(appended_objects.starts_with(&objects));
        let (edited, edited_objects) = original.remove_control(&objects, "label1").unwrap();
        let edited = FormDesign::read(edited).unwrap();
        assert_eq!(
            &edited.bytes[edited.site_data.start + 8..edited.site_records.start],
            &[0, 0x82, 1, 0x6f]
        );
        assert_eq!(&edited.bytes[edited.site_data.end..], &tail);
        for (index, (site, old_index)) in edited.sites.iter().zip([0, 2]).enumerate() {
            let old = &original.sites[old_index];
            assert_eq!(site.name, old.name);
            assert_eq!(site.tab_index, old.tab_index);
            assert_eq!(edited.position(index), original.position(old_index));
            assert_eq!(
                &edited.bytes[site.record.clone()],
                &original.bytes[old.record.clone()]
            );
        }
        let first = original.sites[0].object_length;
        let after = first + original.sites[1].object_length;
        assert_eq!(
            edited_objects,
            [&objects[..first], &objects[after..]].concat()
        );
        assert!(original.remove_control(&objects, "Missing").is_err());
        assert!(
            original
                .remove_control(&objects[..objects.len() - 1], "Label1")
                .is_err()
        );
        original.sites[1].streamed = false;
        assert!(original.remove_control(&objects, "Label1").is_err());

        let (one, one_object) = edited
            .remove_control(&edited_objects, "CommandButton1")
            .unwrap();
        let one = FormDesign::read(one).unwrap();
        assert_eq!(
            &one.bytes[one.site_data.start + 8..one.site_records.start],
            &[0, 1, 0x6f, 0]
        );
        let (empty, no_objects) = one.remove_control(&one_object, "CommandButton2").unwrap();
        assert!(no_objects.is_empty());
        let empty = FormDesign::read(empty).unwrap();
        assert!(empty.sites.is_empty());
        let (inserted, _) = empty
            .append_control(&no_objects, NewControl::Label)
            .unwrap();
        assert_eq!(FormDesign::read(inserted).unwrap().sites[0].id, 4);
    }

    #[test]
    fn reads_scroll_and_spin_records_with_sparse_and_signed_fields() {
        let mut scroll = ((1u32 << 3) | (1 << 4) | (1 << 5) | (1 << 6) | (1 << 7) | (1 << 12))
            .to_le_bytes()
            .to_vec();
        scroll.extend([4, 0, 0, 0]); // Mouse pointer and alignment.
        for field in [10i32, -20, -4, 8, 2540, 635] {
            scroll.extend(field.to_le_bytes());
        }
        let (kind, _, value, width, height, enabled, _) =
            read_numeric_control(&mut Reader::new(&scroll), true).unwrap();
        let ControlKind::Numeric(settings) = kind else {
            panic!("expected numeric control")
        };
        assert_eq!(
            (settings.min, settings.max, value.as_str()),
            (10, -20, "-4")
        );
        assert_eq!((settings.small_change, settings.large_change), (1, Some(8)));
        assert_eq!((width, height, enabled), (72., 18., true));

        let mut spin = (1u32 << 3).to_le_bytes().to_vec();
        spin.extend(635u32.to_le_bytes());
        spin.extend(2540u32.to_le_bytes());
        let (kind, _, value, width, height, enabled, _) =
            read_numeric_control(&mut Reader::new(&spin), false).unwrap();
        let ControlKind::Numeric(settings) = kind else {
            panic!("expected numeric control")
        };
        assert_eq!((settings.min, settings.max, value.as_str()), (0, 100, "0"));
        assert_eq!(
            (settings.orientation, settings.delay, settings.large_change),
            (-1, 50, None)
        );
        assert_eq!((width, height, enabled), (18., 72., true));
        assert!(read_numeric_control(&mut Reader::new(&scroll[..scroll.len() - 1]), true).is_err());
        scroll[12..16].copy_from_slice(&20i32.to_le_bytes());
        assert!(read_numeric_control(&mut Reader::new(&scroll), true).is_err());
    }

    #[test]
    fn loads_nested_frame_storages_without_consuming_root_object_bytes() {
        fn form(site: Option<(&[u8; 4], u16, u32)>) -> Vec<u8> {
            let mut bytes = vec![0, 4, 4, 0, 0, 0, 0, 0, 0, 0];
            bytes.extend(u32::from(site.is_some()).to_le_bytes());
            if let Some((name, kind, object_size)) = site {
                bytes.extend(28u32.to_le_bytes());
                bytes.extend([0, 1, 0, 0]); // Depth and type, aligned.
                bytes.extend([0, 0, 20, 0]); // Site header.
                bytes.extend(0xa5u32.to_le_bytes()); // Name, ID, object size, class.
                bytes.extend(0x8000_0004u32.to_le_bytes());
                bytes.extend(7u32.to_le_bytes());
                bytes.extend(object_size.to_le_bytes());
                bytes.extend(kind.to_le_bytes());
                bytes.extend([0, 0]);
                bytes.extend(name);
                // The record includes the four-byte name in ExtraDataBlock.
                bytes[24..26].copy_from_slice(&24u16.to_le_bytes());
                bytes[14..18].copy_from_slice(&32u32.to_le_bytes());
            } else {
                bytes.extend(0u32.to_le_bytes());
            }
            bytes
        }
        let mut file = cfb::CompoundFile::create(Cursor::new(Vec::<u8>::new())).unwrap();
        file.create_storage_all("/Form/i07/i07").unwrap();
        file.create_stream("/Form/i07/f")
            .unwrap()
            .write_all(&form(Some((b"Nest", 14, 0))))
            .unwrap();
        file.create_stream("/Form/i07/o").unwrap();
        file.create_stream("/Form/i07/i07/f")
            .unwrap()
            .write_all(&form(None))
            .unwrap();
        file.create_stream("/Form/i07/i07/o").unwrap();
        let mut design = FormDesign::read(form(Some((b"Body", 14, 0)))).unwrap();
        design.load_frames(&mut file, Path::new("/Form"), 0);
        let mut runtime = design.instantiate("Form", &[]).unwrap();
        assert_eq!(runtime.controls.len(), 2);
        assert_eq!(runtime.controls[1].name, "Nest");
        assert_eq!(runtime.controls[1].parent, Some(0));
        assert!(runtime.control_enabled(1));
        runtime.controls[0].visible = false;
        assert!(!runtime.control_enabled(1));
    }

    #[test]
    fn preserves_site_tag_tooltip_and_command_flags_when_moving_a_button() {
        let mut site = Vec::new();
        let mask = (1u32 << 0)
            | (1 << 1)
            | (1 << 4)
            | (1 << 5)
            | (1 << 6)
            | (1 << 7)
            | (1 << 8)
            | (1 << 11);
        let flags = 0x1f; // Default, Cancel, Visible, TabStop and Streamed.
        for field in [mask, 0x8000_0004, 0x8000_0003, flags, 16] {
            site.extend(field.to_le_bytes());
        }
        site.extend(7i16.to_le_bytes());
        site.extend(17u16.to_le_bytes());
        site.extend(4u32.to_le_bytes()); // Two UTF-16 code units in the tooltip.
        site.extend(b"Hinttag\0");
        site.extend(2540u32.to_le_bytes());
        site.extend(635u32.to_le_bytes());
        site.extend("説明".encode_utf16().flat_map(u16::to_le_bytes));
        let mut bytes = vec![0, 4, 4, 0, 0, 0, 0, 0, 0, 0];
        bytes.extend(1u32.to_le_bytes());
        bytes.extend(((8 + site.len()) as u32).to_le_bytes());
        bytes.extend([0, 1, 0, 0, 0, 0]);
        bytes.extend((site.len() as u16).to_le_bytes());
        bytes.extend(site);

        let mut objects = vec![0, 2, 12, 0];
        for field in [0u32, 2540, 635] {
            objects.extend(field.to_le_bytes());
        }
        let mut design = FormDesign::read(bytes.clone()).unwrap();
        let original = design.instantiate("Form1", &objects).unwrap();
        assert_eq!(
            (original.controls[0].left, original.controls[0].top),
            (72., 18.)
        );
        design.move_site(0, 18., -36.).unwrap();
        let offset = design.sites[0].position.unwrap();
        assert_eq!(&design.bytes[..offset], &bytes[..offset]);
        assert_eq!(&design.bytes[offset + 8..], &bytes[offset + 8..]);
        let moved = FormDesign::read(design.bytes)
            .unwrap()
            .instantiate("Form1", &objects)
            .unwrap();
        let control = &moved.controls[0];
        let ControlKind::Button(keys) = control.kind else {
            panic!("expected CommandButton");
        };
        assert!(keys.default && keys.cancel);
        assert_eq!((control.tab_index, control.tab_stop), (7, true));
        assert_eq!((control.left, control.top), (18., -36.));
        assert_eq!(
            (control.tag.as_str(), control.tooltip.as_str()),
            ("tag", "説明")
        );
    }

    #[test]
    fn changing_the_form_caption_preserves_other_fields_and_trailing_design_data() {
        let mut bytes = vec![0, 4, 24, 0];
        for word in [
            1u32 << 6 | 1 << 10 | 1 << 19,
            1 << 15,
            0x8000_0003,
            8470,
            6350,
        ] {
            bytes.extend(word.to_le_bytes());
        }
        bytes.extend([b'O', b'l', b'd', 0]);
        let site_data_and_design_tail = [0, 0, 0, 0, 0, 0, 0, 0, 0x19, 0x93];
        bytes.extend(site_data_and_design_tail);

        let mut form = FormDesign::read(bytes.clone()).unwrap();
        assert_eq!(form.caption(), Some("Old"));
        form.rename_caption("Old").unwrap();
        assert_eq!(form.bytes, bytes);
        assert!(!form.changed);
        assert!(form.rename_caption("invalid\ncaption").is_err());
        assert_eq!(form.bytes, bytes);

        let before_size = form.displayed_size();
        form.rename_caption("新しいフォーム").unwrap();
        let edited = FormDesign::read(form.bytes.clone()).unwrap();
        assert_eq!(edited.caption(), Some("新しいフォーム"));
        assert_eq!(edited.displayed_size(), before_size);
        assert_eq!(&form.bytes[4..12], &bytes[4..12]);
        assert!(form.bytes.ends_with(&site_data_and_design_tail));
        assert!(form.changed);

        form.rename_caption("").unwrap();
        let empty = FormDesign::read(form.bytes).unwrap();
        assert_eq!(empty.caption(), Some(""));
        assert!(empty.bytes.ends_with(&site_data_and_design_tail));
    }

    #[test]
    fn inserts_a_caption_into_a_form_without_a_caption_field() {
        let mask = (1u32 << 6) | (1 << 10) | (1 << 11) | (1 << 16) | (1 << 23) | (1 << 27);
        let mut body = mask.to_le_bytes().to_vec();
        body.extend((1u32 << 15).to_le_bytes());
        body.extend([4, 2, 0xab, 0xcd]);
        body.extend(32_000u32.to_le_bytes());
        let sizes = [8470u32, 6350, 12700, 7620].map(u32::to_le_bytes).concat();
        body.extend_from_slice(&sizes);
        let mut bytes = super::persisted_record(0x0400, &body).unwrap();
        let site_data_and_tail = [0, 0, 0, 0, 0, 0, 0, 0, 0x19, 0x93];
        bytes.extend(site_data_and_tail);

        let mut form = FormDesign::read(bytes.clone()).unwrap();
        assert_eq!(form.caption(), None);
        assert!(form.rename_caption("invalid\ncaption").is_err());
        assert_eq!(form.bytes, bytes);
        let size = form.displayed_size();
        form.rename_caption("日本語").unwrap();
        assert_eq!(form.caption(), Some("日本語"));
        assert_eq!(form.displayed_size(), size);
        assert!(form.bytes.ends_with(&site_data_and_tail));

        let mut stream = Reader::new(&form.bytes);
        let mut record = stream.record(0x0400).unwrap();
        let (mask, fields) = record.fields(super::FORM_FIELDS).unwrap();
        assert_ne!(mask & (1 << 19), 0);
        assert_eq!((fields[16], fields[23], fields[27]), (4, 2, 32_000));
        assert_eq!(record.take(sizes.len()).unwrap(), sizes);
        assert_eq!(record.string(fields[19]).unwrap(), "日本語");

        let blank = FormDesign::read(bytes)
            .unwrap()
            .empty_template("UserForm2")
            .unwrap();
        assert_eq!(FormDesign::read(blank).unwrap().caption(), Some("UserForm2"));
    }

    #[test]
    fn vba_form_viewport_reads_persisted_scroll_flags_extent_and_position() {
        let mask = (1u32 << 6) | (1 << 9) | (1 << 10) | (1 << 11) | (1 << 12);
        let mut body = mask.to_le_bytes().to_vec();
        body.extend((1u32 << 15).to_le_bytes());
        body.extend([0b0111, 0xAB, 0xCD, 0xEF]);
        for value in [5080u32, 3810, 10160, 7620, 1270, 2540] {
            body.extend(value.to_le_bytes());
        }
        let mut bytes = super::persisted_record(0x0400, &body).unwrap();
        bytes.extend([0; 8]);
        let design = FormDesign::read(bytes.clone()).unwrap();
        let mut form = design.instantiate("UserForm1", &[]).unwrap();
        let scroll = form.viewport(None);
        assert_eq!((scroll.bars, scroll.keep_visible), (3, 1));
        assert_eq!(scroll.extent, [288., 216.]);
        assert_eq!(scroll.offset(form.viewport_size(None)), [36., 72.]);
        assert!(form.scroll_viewport(None, [-200., 200.]));
        assert_eq!(form.viewport(None).position, [0., 108.]);
        assert!(!form.scroll_viewport(None, [0., 1.]));
        assert_eq!(design.bytes, bytes);
    }

    #[test]
    fn vba_form_reads_persisted_cycle_without_changing_adjacent_fields() {
        let mask = (1u32 << 6) | (1 << 16) | (1 << 17);
        let mut body = mask.to_le_bytes().to_vec();
        body.extend((1u32 << 15).to_le_bytes());
        body.extend([2, 1, 0xab, 0xcd]);
        let mut bytes = super::persisted_record(0x0400, &body).unwrap();
        bytes.extend([0; 8]);
        let form = FormDesign::read(bytes.clone()).unwrap();
        let runtime = form.instantiate("UserForm1", &[]).unwrap();
        assert!(runtime.visibility.tab_cycles.contains(&None));
        assert_eq!(form.bytes, bytes);
        let edited = form.cycle_bytes(false).unwrap();
        let mut expected = bytes;
        expected[12] = 0;
        assert_eq!(edited, expected);
    }

    #[test]
    fn vba_userform_reads_persisted_list_column_headings_flag() {
        let mut bytes = ((1u64 << 6) | 1).to_le_bytes().to_vec();
        bytes.extend((super::MORPH_DEFAULT_FLAGS | super::MORPH_COLUMN_HEADS).to_le_bytes());
        bytes.extend([7, 0, 0, 0]);
        let (_, settings) = read_morph_control(
            &mut Reader::new(&bytes), ControlKind::ComboBox { editable: false },
        ).unwrap();
        assert!(settings.column_heads);
        bytes[9] &= !(1 << 2);
        let (_, settings) = read_morph_control(
            &mut Reader::new(&bytes), ControlKind::ComboBox { editable: false },
        ).unwrap();
        assert!(!settings.column_heads);
    }

    #[test]
    fn reads_both_combobox_display_styles() {
        let mut data = Vec::new();
        data.extend(((1u32 << 6) | (1 << 8)).to_le_bytes());
        data.extend(0u32.to_le_bytes());
        data.extend([7, 0, 0, 0]);
        data.extend(5080u32.to_le_bytes());
        data.extend(635u32.to_le_bytes());
        let combo = ControlKind::ComboBox { editable: false };
        let ((kind, _, _, width, height, _, _), settings) =
            read_morph_control(&mut Reader::new(&data), combo).unwrap();
        assert!(kind == combo);
        assert_eq!((width, height), (144., 18.));
        assert_eq!(settings.drop_down_rows, Some(8));
        assert_eq!(settings.list_width, 0.);
        data[8] = 3;
        let ((kind, ..), _) = read_morph_control(&mut Reader::new(&data), combo).unwrap();
        assert!(kind == ControlKind::ComboBox { editable: true });
        data[8] = 2;
        assert!(read_morph_control(&mut Reader::new(&data), combo).is_err());
        data[0..4].copy_from_slice(&((1u32 << 6) | (1 << 8) | (1 << 14)).to_le_bytes());
        data[8..12].copy_from_slice(&[7, 0, 3, 0]);
        let ((kind, ..), settings) = read_morph_control(&mut Reader::new(&data), combo).unwrap();
        assert!(kind == combo);
        assert_eq!(settings.drop_down_rows, Some(3));
        data[0..4].copy_from_slice(&((1u32 << 6) | (1 << 8) | (1 << 10) | (1 << 14)).to_le_bytes());
        data.splice(
            8..12,
            [7, 0, 0, 0]
                .into_iter()
                .chain(5080u32.to_le_bytes())
                .chain([3, 0, 0, 0]),
        );
        let (_, settings) = read_morph_control(&mut Reader::new(&data), combo).unwrap();
        assert_eq!(settings.list_width, 144.);
        assert_eq!(settings.drop_down_rows, Some(3));
        assert!(!settings.option_style);
        data[0..4].copy_from_slice(
            &((1u32 << 6) | (1 << 8) | (1 << 10) | (1 << 14) | (1 << 17)).to_le_bytes(),
        );
        data[18] = 1;
        let (_, settings) = read_morph_control(&mut Reader::new(&data), combo).unwrap();
        assert!(settings.option_style);
        data[18] = 2;
        assert!(read_morph_control(&mut Reader::new(&data), combo).is_err());
    }

    #[test]
    fn vba_userform_reads_container_std_font_without_consuming_the_next_record() {
        let mut bytes = super::STD_FONT.to_vec();
        bytes.push(1);
        bytes.extend(128_i16.to_le_bytes());
        bytes.push(0x0e);
        bytes.extend(700_i16.to_le_bytes());
        bytes.extend(92_500_u32.to_le_bytes());
        bytes.extend([5, b'A', b'r', b'i', b'a', b'l', 0x7b]);
        let mut reader = super::Reader::new(&bytes);
        let font = reader.form_font().unwrap().unwrap();
        assert_eq!((font.family.as_str(), font.charset, font.weight, font.size), ("Arial", 128, 700, 92_500));
        assert!(font.italic && font.underline && font.strikethrough);
        assert_eq!(reader.packed_word(1).unwrap(), 0x7b);
        assert!(super::Reader::new(&bytes[..bytes.len() - 2]).form_font().is_err());
    }

    #[test]
    fn vba_userform_caption_reads_font_properties_from_textprops() {
        let original = super::new_control_object(super::NewControl::CommandButton, "CommandButton1").unwrap();
        let mut object = original;
        let (range, _) = super::control_text_props(&object, 17).unwrap();
        let mut body = Vec::new();
        body.extend(0xf7_u32.to_le_bytes());
        body.extend((0x8000_0000_u32 | 4).to_le_bytes());
        body.extend(0x0e_u32.to_le_bytes());
        body.extend(225_u32.to_le_bytes());
        body.extend([128, 42, 3, 0]); // Charset, pitch/family, alignment and padding.
        body.extend(600_u16.to_le_bytes());
        body.extend([0, 0]);
        body.extend(b"Test");
        body.extend([0xde, 0xad, 0xbe, 0xef]);
        let mut record = vec![0, 2];
        record.extend((body.len() as u16).to_le_bytes());
        record.extend(body);
        object.splice(range, record);
        object.extend([0x55, 0xaa]);

        let font = super::read_control_font(&object, 17).unwrap();
        assert_eq!(font.family, "Test");
        assert_eq!((font.size, font.weight, font.charset), (112_500, 600, 128));
        assert!(font.italic && font.underline && font.strikethrough);

        assert_eq!(super::write_control_font(&object, 17, "Test", 225).unwrap(), object);
        let edited = super::write_control_font(&object, 17, "游ゴシック", 232).unwrap();
        let after = super::read_control_font(&edited, 17).unwrap();
        assert_eq!(after.family, "游ゴシック");
        assert_eq!(after.size, 116_000);
        assert_eq!(after.weight, font.weight);
        assert_eq!(after.charset, font.charset);
        assert!(after.italic && after.underline && after.strikethrough);
        let (range, mut properties) = super::control_text_props(&edited, 17).unwrap();
        let (_, fields) = properties.fields(&super::TEXT_PROPS_FIELDS).unwrap();
        assert_eq!((fields[5], fields[6]), (42, 3));
        assert!(edited[..range.end].ends_with(&[0xde, 0xad, 0xbe, 0xef]));
        assert_eq!(&edited[range.end..], [0x55, 0xaa]);
    }

    #[test]
    fn reads_match_entry_from_morph_data() {
        let mut data = Vec::new();
        let mask = (1u32 << 6) | (1 << 8) | (1 << 16);
        data.extend(mask.to_le_bytes());
        data.extend(0u32.to_le_bytes());
        data.extend([2, 0, 0, 0]);
        data.extend(5080u32.to_le_bytes());
        data.extend(635u32.to_le_bytes());
        for (code, expected) in [(0, MatchEntry::FirstLetter), (1, MatchEntry::Complete), (2, MatchEntry::None)] {
            data[9] = code;
            let (_, settings) = read_morph_control(&mut Reader::new(&data), ControlKind::ListBox).unwrap();
            assert_eq!(settings.match_entry, expected);
        }
        data[9] = 3;
        assert!(read_morph_control(&mut Reader::new(&data), ControlKind::ListBox).is_err());
    }

    #[test]
    fn vba_reads_locked_morph_flags_for_choices_and_lists() {
        for (kind, display) in [
            (ControlKind::ListBox, 2), (ControlKind::CheckBox, 4),
            (ControlKind::OptionButton, 5), (ControlKind::ToggleButton, 6),
        ] {
            for locked in [false, true] {
                let mut data = Vec::new();
                let mask = 1_u32 | (1 << 6) | (1 << 8);
                let flags = super::MORPH_DEFAULT_FLAGS | (u32::from(locked) << 2);
                for field in [mask, 0, flags, display, 5080, 635] {
                    data.extend(field.to_le_bytes());
                }
                let (_, settings) = read_morph_control(&mut Reader::new(&data), kind).unwrap();
                assert_eq!(settings.editing.locked, locked);
            }
        }
    }

    #[test]
    fn reads_enter_field_behavior_from_text_box_and_combo_box_morph_flags() {
        use super::{MORPH_ENTER_FIELD, MORPH_TEXT_FLAGS};
        for (kind, display, flags) in [
            (ControlKind::TextBox, 1, MORPH_TEXT_FLAGS),
            (ControlKind::ComboBox { editable: true }, 3, MORPH_TEXT_FLAGS),
        ] {
            for recall in [false, true] {
                let mut data = Vec::new();
                let mask = 1_u32 | (1 << 6) | (1 << 8);
                let bits = flags | if recall { MORPH_ENTER_FIELD } else { 0 };
                for field in [mask, 0, bits] {
                    data.extend(field.to_le_bytes());
                }
                data.extend([display, 0, 0, 0]);
                data.extend(5080_u32.to_le_bytes());
                data.extend(635_u32.to_le_bytes());
                let (_, settings) = read_morph_control(&mut Reader::new(&data), kind).unwrap();
                assert_eq!(settings.editing.recall_selection, recall);
            }
        }
    }

    #[test]
    fn reads_password_character_from_morph_data() {
        let mask = (1_u32 << 8) | (1 << 9);
        let mut data = mask.to_le_bytes().to_vec();
        data.extend(0_u32.to_le_bytes());
        data.extend(('※' as u16).to_le_bytes());
        data.extend([0, 0]);
        data.extend(5080_u32.to_le_bytes());
        data.extend(635_u32.to_le_bytes());
        let (_, settings) = read_morph_control(&mut Reader::new(&data), ControlKind::TextBox).unwrap();
        assert_eq!(settings.editing.password_char, '※' as u16);
    }

    #[test]
    fn reads_locked_combo_box_length_from_morph_data() {
        let mut data = Vec::new();
        let mask = 1u32 | (1 << 3) | (1 << 6) | (1 << 8);
        for field in [mask, 0, 0x6c80_181f, 12] {
            data.extend(field.to_le_bytes());
        }
        data.extend([3, 0, 0, 0]);
        data.extend(5080u32.to_le_bytes());
        data.extend(635u32.to_le_bytes());
        let kind = ControlKind::ComboBox { editable: true };
        let ((actual, ..), settings) = read_morph_control(&mut Reader::new(&data), kind).unwrap();
        let editing = settings.editing;
        assert!(actual == kind);
        assert!(editing.locked);
        assert!(editing.match_required);
        assert!(editing.auto_tab);
        assert_eq!(editing.max_length, 12);
        data[12..16].copy_from_slice(&u32::MAX.to_le_bytes());
        assert!(read_morph_control(&mut Reader::new(&data), kind).is_err());
    }

    #[test]
    fn reads_list_box_size_and_rejects_unsupported_selection_modes() {
        let record = |columns: u16, multi_select: u8| {
            let mut bytes = Vec::new();
            for field in [(1u32 << 8) | (1 << 13) | (1 << 21), 0] {
                bytes.extend(field.to_le_bytes());
            }
            bytes.extend(columns.to_le_bytes());
            bytes.extend([multi_select, 0]);
            bytes.extend(5080u32.to_le_bytes());
            bytes.extend(2540u32.to_le_bytes());
            bytes
        };
        let supported = record(1, 0);
        let ((kind, _, _, width, height, _, _), settings) =
            read_morph_control(&mut Reader::new(&supported), ControlKind::ListBox).unwrap();
        assert!(kind == ControlKind::ListBox);
        assert_eq!((width, height), (144., 72.));
        assert_eq!(settings.multi_selection, 0);
        for mode in [1, 2] {
            let multi = record(1, mode);
            let (_, settings) =
                read_morph_control(&mut Reader::new(&multi), ControlKind::ListBox).unwrap();
            assert_eq!(settings.multi_selection, mode);
        }
        let columns = record(3, 0);
        let (_, settings) = read_morph_control(&mut Reader::new(&columns), ControlKind::ListBox).unwrap();
        assert_eq!(settings.column_count, 3);
        for unsupported in [record(257, 0), record(1, 3)] {
            assert!(
                read_morph_control(&mut Reader::new(&unsupported), ControlKind::ListBox).is_err()
            );
        }
    }

    #[test]
    fn reads_persisted_toggle_value_and_caption_from_the_morph_data_record() {
        let mask = 1u32 | 1 << 8 | 1 << 22 | 1 << 23;
        let mut bytes = Vec::new();
        for word in [
            mask,
            1,
            1,
            0x8000_0001,
            0x8000_0004,
            0x8000_0004,
            2540,
            1270,
        ] {
            bytes.extend(word.to_le_bytes());
        }
        bytes.extend([b'1', 0, 0, 0]);
        bytes.extend(b"Test");
        bytes.extend(b"Grp1");
        let mut framed = vec![0, 2];
        framed.extend((bytes.len() as u16).to_le_bytes());
        framed.extend(&bytes);
        framed.extend([0x12, 0x34]);
        let edit = |data: &[u8], key| {
            super::write_optional_word(data, &super::MORPH_FIELDS, super::MORPH_ACCELERATOR, key)
                .unwrap()
        };
        let edited = edit(&framed, 84);
        let mut record = Reader::new(&edited).record(0x0200).unwrap();
        let (choice, settings) = read_morph_control(&mut record, ControlKind::OptionButton).unwrap();
        assert_eq!(choice.6, "Grp1");
        assert_eq!(settings.editing.accelerator, 84);
        assert_eq!(edit(&edited, 0), framed);
        for kind in [
            ControlKind::CheckBox,
            ControlKind::ToggleButton,
            ControlKind::OptionButton,
        ] {
            let (control, _) = read_morph_control(&mut Reader::new(&bytes), kind).unwrap();
            assert!(control.0 == kind);
            assert_eq!((&*control.1, &*control.2), ("Test", "1"));
            assert_eq!((control.3, control.4), (72., 36.));
            assert!(!control.5);
            assert_eq!(control.6, "Grp1");
        }
    }
}
