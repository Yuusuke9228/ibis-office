// SPDX-License-Identifier: AGPL-3.0-only

use super::{HostError, Value, range_geometry_argument};

pub(super) enum ImportEncoding {
    Dos437,
    Latin1,
    Ascii,
    Utf7,
    Standard(ibis_formats::csv::TextEncoding),
    CodePage(&'static ibis_formats::csv::encoding_rs::Encoding),
}

fn text_encoding(origin: Option<&Value>) -> Result<ImportEncoding, HostError> {
    use ImportEncoding::{CodePage, Standard};
    use ibis_formats::csv::{TextEncoding, encoding_rs as enc};
    Ok(match range_geometry_argument(origin)? {
        None | Some(0 | 2) => Standard(TextEncoding::Auto),
        Some(1) => CodePage(enc::MACINTOSH),
        Some(3 | 437) => ImportEncoding::Dos437,
        Some(866) => CodePage(enc::IBM866),
        Some(20127) => ImportEncoding::Ascii,
        Some(20866) => CodePage(enc::KOI8_R),
        Some(21866) => CodePage(enc::KOI8_U),
        Some(28591) => ImportEncoding::Latin1,
        Some(28592) => CodePage(enc::ISO_8859_2),
        Some(28595) => CodePage(enc::ISO_8859_5),
        Some(28597) => CodePage(enc::ISO_8859_7),
        Some(28599) => CodePage(enc::WINDOWS_1254),
        Some(28605) => CodePage(enc::ISO_8859_15),
        Some(65000) => ImportEncoding::Utf7,
        Some(932) => Standard(TextEncoding::ShiftJis),
        Some(65001) => Standard(TextEncoding::Utf8),
        Some(1200) => Standard(TextEncoding::Utf16),
        Some(874) => CodePage(enc::WINDOWS_874),
        Some(936) => CodePage(enc::GBK),
        Some(949) => CodePage(enc::EUC_KR),
        Some(950) => CodePage(enc::BIG5),
        Some(10000) => CodePage(enc::MACINTOSH),
        Some(20932) => CodePage(enc::EUC_JP),
        Some(54936) => CodePage(enc::GB18030),
        Some(page @ 1250..=1258) => {
            let label = format!("windows-{page}");
            CodePage(
                enc::Encoding::for_label(label.as_bytes())
                    .ok_or_else(|| HostError::new(1004, "Unsupported Windows code page"))?,
            )
        }
        _ => return Err(HostError::new(1004, "Unsupported text Origin or code page")),
    })
}

// Workbooks.Open accepts only XlPlatform. OpenText also accepts numeric code pages.
pub(super) fn open_encoding(
    origin: Option<&Value>,
    ansi_code_page: u16,
) -> Result<ImportEncoding, HostError> {
    match range_geometry_argument(origin)? {
        None | Some(1..=3) => open_text_encoding(origin, ansi_code_page),
        _ => Err(HostError::new(1004, "Invalid Workbooks.Open Origin")),
    }
}

// Japanese Windows Excel resolves the legacy Western Windows and Mac
// origins through the local code page. Explicit Unicode origins differ
// from automatic detection when a file starts with a byte order mark.
pub(super) fn open_text_encoding(
    origin: Option<&Value>,
    ansi_code_page: u16,
) -> Result<ImportEncoding, HostError> {
    match range_geometry_argument(origin)? {
        Some(0..=3 | 850 | 1252 | 10000) if ansi_code_page == 932 => Ok(ImportEncoding::Standard(
            ibis_formats::csv::TextEncoding::ShiftJis,
        )),
        Some(1200) if ansi_code_page == 932 || cfg!(windows) => {
            Err(HostError::new(1004, "Invalid OpenText Origin"))
        }
        _ => text_encoding(origin),
    }
}

pub(super) fn decode_text(bytes: &[u8], encoding: &ImportEncoding) -> Result<String, HostError> {
    match encoding {
        ImportEncoding::Utf7 => utf7(bytes).ok_or_else(|| HostError::new(1004, "Invalid UTF-7")),
        ImportEncoding::Ascii if !bytes.is_ascii() => Err(HostError::new(1004, "Invalid ASCII")),
        ImportEncoding::Ascii | ImportEncoding::Latin1 => {
            Ok(bytes.iter().copied().map(char::from).collect())
        }
        ImportEncoding::Dos437 => Ok(bytes
            .iter()
            .map(|&byte| {
                if byte < 128 {
                    char::from(byte)
                } else {
                    DOS_HIGH[(byte - 128) as usize]
                }
            })
            .collect()),
        ImportEncoding::Standard(encoding) => ibis_formats::csv::decode_as(bytes, *encoding)
            .map_err(|error| HostError::new(1004, error.to_string())),
        ImportEncoding::CodePage(encoding) => encoding
            .decode_without_bom_handling_and_without_replacement(bytes)
            .map(|text| text.into_owned())
            .ok_or_else(|| HostError::new(1004, "Invalid text for the selected code page")),
    }
}

// Upper half of the IBM PC code page (the lower half is ASCII).
const DOS_HIGH: [char; 128] = [
    'Ç', 'ü', 'é', 'â', 'ä', 'à', 'å', 'ç', 'ê', 'ë', 'è', 'ï', 'î', 'ì', 'Ä', 'Å', 'É', 'æ', 'Æ',
    'ô', 'ö', 'ò', 'û', 'ù', 'ÿ', 'Ö', 'Ü', '¢', '£', '¥', '₧', 'ƒ', 'á', 'í', 'ó', 'ú', 'ñ', 'Ñ',
    'ª', 'º', '¿', '⌐', '¬', '½', '¼', '¡', '«', '»', '░', '▒', '▓', '│', '┤', '╡', '╢', '╖', '╕',
    '╣', '║', '╗', '╝', '╜', '╛', '┐', '└', '┴', '┬', '├', '─', '┼', '╞', '╟', '╚', '╔', '╩', '╦',
    '╠', '═', '╬', '╧', '╨', '╤', '╥', '╙', '╘', '╒', '╓', '╫', '╪', '┘', '┌', '█', '▄', '▌', '▐',
    '▀', 'α', 'ß', 'Γ', 'π', 'Σ', 'σ', 'µ', 'τ', 'Φ', 'Θ', 'Ω', 'δ', '∞', 'φ', 'ε', '∩', '≡', '±',
    '≥', '≤', '⌠', '⌡', '÷', '≈', '°', '∙', '·', '√', 'ⁿ', '²', '■', '\u{a0}',
];

// UTF-7 shifted runs carry big-endian UTF-16 units without base64 padding.
// Keep at most one partial unit in the accumulator and reject stray bits.
fn utf7(input: &[u8]) -> Option<String> {
    if !input.is_ascii() {
        return None;
    }
    let mut iter = input.iter().copied().peekable();
    let mut result = String::with_capacity(input.len());
    let mut units = Vec::new();
    while let Some(byte) = iter.next() {
        if byte != b'+' {
            result.push(char::from(byte));
            continue;
        }
        if iter.next_if_eq(&b'-').is_some() {
            result.push('+');
            continue;
        }
        units.clear();
        let (mut bits, mut count) = (0_u32, 0);
        while let Some(&next) = iter.peek() {
            let digit = match next {
                b'A'..=b'Z' => next - b'A',
                b'a'..=b'z' => next - b'a' + 26,
                b'0'..=b'9' => next - b'0' + 52,
                b'+' => 62,
                b'/' => 63,
                _ => break,
            };
            iter.next();
            bits = (bits << 6) | u32::from(digit);
            count += 6;
            if count >= 16 {
                count -= 16;
                units.push((bits >> count) as u16);
                bits &= (1 << count) - 1;
            }
        }
        if units.is_empty() || bits != 0 || count > 4 {
            return None;
        }
        for ch in char::decode_utf16(units.iter().copied()) {
            result.push(ch.ok()?);
        }
        iter.next_if_eq(&b'-');
    }
    Some(result)
}

#[test]
fn vba_utf7_checks_shift_boundaries_and_surrogates() {
    assert_eq!(utf7(b"+- +Z3FO rA-").as_deref(), None);
    assert_eq!(utf7(b"+- +Z3FOrA!+2D3eAA-").as_deref(), Some("+ 東京!😀"));
    for invalid in [
        b"+".as_slice(),
        b"+A-",
        b"+AAEAA-",
        b"+Z3FOrB-",
        b"+2AA-",
        b"\xff",
    ] {
        assert!(utf7(invalid).is_none(), "{invalid:?}");
    }
}
