// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

//! MS-QDEFF workbook-local, connection-only queries. Never evaluate M while opening a book.
use base64::{Engine, engine::general_purpose::STANDARD};
use ibis_doc_model::query::{Query, Source, m_to_query, query_to_m};
use ibis_ooxml::zip::{Archive, EntryMeta, Writer};
pub(crate) const NS: &str = "http://schemas.microsoft.com/DataMashup";
const SECTION: &str = "Formulas/Section1.m";
const LIMIT: usize = 1024 * 1024;

fn block(out: &mut Vec<u8>, data: &[u8]) {
    out.extend_from_slice(&(data.len() as u32).to_le_bytes());
    out.extend_from_slice(data);
}

fn local(q: &Query) -> bool {
    matches!(q.source, Source::Blank | Source::Table(_)) && q.output.is_none()
}

pub(crate) fn encode(queries: &[Query]) -> Option<String> {
    let mut m = String::from("section Section1;\r\n");
    let mut meta = String::from(concat!(
        "\u{feff}",
        r#"<?xml version="1.0" encoding="utf-8"?>"#,
        r#"<LocalPackageMetadataFile xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">"#,
        r#"<Items><Item><ItemLocation><ItemType>AllFormulas</ItemType><ItemPath /></ItemLocation>"#,
        r#"<StableEntries><Entry Type="Relationships" Value="sAAAAAA==" /></StableEntries></Item>"#
    ));
    for q in queries {
        if !local(q)
            || q.name.is_empty()
            || q.name.len() > 255
            || q.name
                .chars()
                .any(|c| c.is_control() || matches!(c, '/' | '#' | '%'))
        {
            return None;
        }
        let code = query_to_m(q);
        if code.len() > LIMIT || m.len() + code.len() > LIMIT {
            return None;
        }
        let id = q.name.replace('"', "\"\"");
        m.push_str(&format!("shared #\"{id}\" = {code};\r\n"));
        // Excel indexes formula metadata by escaped section path and stable QueryID.
        let mut path = String::new();
        for byte in q.name.bytes() {
            if byte.is_ascii_alphanumeric() || b"-_.~".contains(&byte) {
                path.push(char::from(byte));
            } else {
                path.push_str(&format!("%{byte:02X}"));
            }
        }
        let guid = crate::save::xlsx::threaded_guid(&format!("query:{}", q.name));
        let guid = guid.trim_matches(['{', '}']).to_ascii_lowercase();
        meta.push_str(&format!(r#"<Item><ItemLocation><ItemType>Formula</ItemType><ItemPath>Section1/{path}</ItemPath></ItemLocation><StableEntries><Entry Type="FillEnabled" Value="l0" /><Entry Type="QueryID" Value="s{guid}" /><Entry Type="BufferNextRefresh" Value="l1" /></StableEntries></Item>"#));
    }
    meta.push_str("</Items></LocalPackageMetadataFile>");
    let mut package = Writer::new();
    const HEADER: &str = "\u{feff}<?xml version=\"1.0\" encoding=\"utf-8\"?>";
    const NS_DECL: &str = r#"xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance""#;
    let config = format!(
        "{HEADER}<Package {NS_DECL}><Version>2.21.0.0</Version><MinVersion>2.21.0.0</MinVersion><Culture>en-US</Culture></Package>"
    );
    let types = format!(
        r#"{HEADER}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="text/xml" /><Default Extension="m" ContentType="application/x-ms-m" /></Types>"#
    );
    package
        .add("Config/Package.xml", EntryMeta::new(), config.as_bytes())
        .ok()?;
    package
        .add("[Content_Types].xml", EntryMeta::new(), types.as_bytes())
        .ok()?;
    package.add(SECTION, EntryMeta::new(), m.as_bytes()).ok()?;
    let mut data = vec![0; 4];
    block(&mut data, &package.finish().ok()?);
    let permissions = format!(
        "{HEADER}<PermissionList {NS_DECL}><CanEvaluateFuturePackages>false</CanEvaluateFuturePackages><FirewallEnabled>true</FirewallEnabled></PermissionList>"
    );
    block(&mut data, permissions.as_bytes());
    let mut metadata = vec![0; 4];
    block(&mut metadata, meta.as_bytes());
    block(&mut metadata, &Writer::new().finish().ok()?);
    block(&mut data, &metadata);
    // The documented unbound representation for a newly created package.
    block(&mut data, &[0]);
    Some(format!(
        r#"<DataMashup xmlns="{NS}">{}</DataMashup>"#,
        STANDARD.encode(data)
    ))
}

pub(crate) fn read(xml: &str) -> Option<Vec<Query>> {
    if xml.len() > 4 * LIMIT {
        return None;
    }
    let doc = roxmltree::Document::parse(xml).ok()?;
    let root = doc.root_element();
    if !root.has_tag_name((NS, "DataMashup")) {
        return None;
    }
    let text: String = root.text()?.split_whitespace().collect();
    let bytes = STANDARD.decode(text).ok()?;
    if bytes.get(..4)? != [0; 4] {
        return None;
    }
    let n = u32::from_le_bytes(bytes.get(4..8)?.try_into().ok()?) as usize;
    let zip = Archive::new(bytes.get(8..8usize.checked_add(n)?)?.into()).ok()?;
    let entry = zip
        .entries()
        .iter()
        .find(|e| e.name == SECTION && e.size <= LIMIT)?;
    let buf = zip.read(entry).ok()?;
    parse(std::str::from_utf8(&buf).ok()?)
}

fn parse(code: &str) -> Option<Vec<Query>> {
    let mut rest = code
        .trim_start_matches('\u{feff}')
        .trim_start()
        .strip_prefix("section Section1;")?
        .trim();
    let mut result: Vec<Query> = Vec::new();
    while !rest.is_empty() {
        let decl = rest.strip_prefix("shared ")?.trim_start();
        let mut quoted = false;
        let mut eq = None;
        let mut end = None;
        for (i, c) in decl.char_indices() {
            match c {
                '"' => quoted = !quoted,
                '=' if !quoted && eq.is_none() => eq = Some(i),
                ';' if !quoted => {
                    end = Some(i);
                    break;
                }
                _ => (),
            }
        }
        let (eq, end) = (eq?, end?);
        let raw = decl.get(..eq)?.trim();
        let name = if let Some(t) = raw.strip_prefix("#\"") {
            t.strip_suffix('"')?.replace("\"\"", "\"")
        } else {
            raw.to_owned()
        };
        if name.is_empty()
            || result.len() >= 256
            || result.iter().any(|q| q.name.eq_ignore_ascii_case(&name))
        {
            return None;
        }
        let q = m_to_query(
            decl.get(eq + 1..end)?.trim(),
            &Query::new(&name, Source::Blank),
        )
        .ok()?;
        if !local(&q) {
            return None;
        }
        result.push(q);
        rest = decl.get(end + 1..)?.trim_start();
    }
    Some(result)
}

#[test]
fn local_mashup_round_trip() {
    let qs = vec![
        Query::new("売上; 集計", Source::Table("SalesTable".into())),
        Query::new("Blank", Source::Blank),
    ];
    let xml = encode(&qs).unwrap();
    assert_eq!(read(&xml).unwrap(), qs);
    assert!(read(&xml[..xml.len() / 2]).is_none());
    assert!(
        parse("section Section1; shared A = let Source = #table({}, {}) in Source; shared B =")
            .is_none()
    );
}
