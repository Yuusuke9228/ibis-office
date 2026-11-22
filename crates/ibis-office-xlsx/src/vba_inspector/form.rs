// SPDX-License-Identifier: AGPL-3.0-only

//! In-place position edits for the MS-OFORMS Form stream.

const FORM_FIELDS: &[usize; 28] = &[
    0, 4, 4, 4, 0, 0, 4, 1, 1, 1, 0, 0, 0, 4, 0, 2, 1, 1, 4, 4, 2, 2, 4, 1, 0, 1, 4, 4,
];
const SITE_FIELDS: &[usize; 15] = &[4, 4, 4, 4, 4, 4, 2, 2, 0, 2, 0, 4, 4, 4, 4];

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
        let mut value = [0; 4];
        value[..width].copy_from_slice(self.take(width)?);
        Ok(u32::from_le_bytes(value))
    }

    fn record(&mut self, version: u32) -> Result<Self, String> {
        if self.word(2)? != version {
            return Err(invalid());
        }
        let size = self.word(2)? as usize;
        Ok(Self::new(self.take(size)?))
    }

    fn fields<const N: usize>(&mut self, sizes: &[usize; N]) -> Result<(u32, [u32; N]), String> {
        let mask = self.word(4)?;
        if mask >> N != 0 {
            return Err(invalid());
        }
        let mut data = [0; N];
        for (index, &width) in sizes.iter().enumerate() {
            if width > 0 && mask & (1 << index) != 0 {
                data[index] = self.word(width)?;
            }
        }
        self.align(4)?;
        Ok((mask, data))
    }

    fn string(&mut self, length: u32) -> Result<String, String> {
        let count = (length & 0x7fff_ffff) as usize;
        if count > 65536 {
            return Err(invalid());
        }
        let bytes = self.take(count)?;
        self.align(4)?;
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

pub(super) struct Site {
    pub name: String,
    pub depth: u8,
    pub kind: u16,
    position: Option<usize>,
}

pub(super) struct FormDesign {
    pub bytes: Vec<u8>,
    pub sites: Vec<Site>,
    pub changed: bool,
}

impl FormDesign {
    pub fn read(bytes: Vec<u8>) -> Result<Self, String> {
        let mut stream = Reader::new(&bytes);
        let mut form = stream.record(0x0400)?;
        let (mask, data) = form.fields(FORM_FIELDS)?;
        if mask & ((1 << 15) | (1 << 20) | (1 << 21)) != 0 {
            return Err("Preview of this UserForm's embedded font, pointer, or picture requires an unsupported layout".into());
        }
        if data[6] & (1 << 15) == 0 {
            let classes = stream.word(2)?;
            for _ in 0..classes {
                stream.record(0)?;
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
            let depth = records.word(1)? as u8;
            let flags = records.word(1)?;
            let quantity = if flags & 0x80 == 0 {
                if flags != 1 {
                    return Err(invalid());
                }
                1
            } else {
                if records.word(1)? != 1 {
                    return Err(invalid());
                }
                (flags & 0x7f) as usize
            };
            if quantity == 0 || depths.len() + quantity > count {
                return Err(invalid());
            }
            depths.resize(depths.len() + quantity, depth);
        }
        records.align(4)?;
        let mut sites = Vec::with_capacity(count);
        for depth in depths {
            records.align(2)?;
            let body = start + records.cursor + 4;
            let mut site = records.record(0)?;
            let (mask, values) = site.fields(SITE_FIELDS)?;
            let name = site.string(values[0])?;
            if mask & 2 != 0 {
                site.string(values[1])?;
            }
            let position = if mask & (1 << 8) != 0 {
                site.align(4)?;
                let offset = body + site.cursor;
                site.take(8)?;
                Some(offset)
            } else {
                None
            };
            let kind = if mask & (1 << 7) != 0 {
                values[7] as u16
            } else {
                0x7fff
            };
            sites.push(Site {
                name,
                depth,
                kind,
                position,
            });
        }
        Ok(Self {
            bytes,
            sites,
            changed: false,
        })
    }

    pub fn position(&self, index: usize) -> Option<(f64, f64)> {
        let offset = self.sites.get(index)?.position?;
        let value = |start: usize| {
            let raw = i32::from_le_bytes(self.bytes[start..start + 4].try_into().unwrap());
            f64::from(raw) * 72. / 2540.
        };
        Some((value(offset), value(offset + 4)))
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
}
