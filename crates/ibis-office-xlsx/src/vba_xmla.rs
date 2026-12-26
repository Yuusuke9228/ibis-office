// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

//! Operator-provisioned XMLA Execute. No workbook strings become MDX.
use super::{CACHE, approved, response, token};
use ibis_doc_model::{CellValue, Sheet};
use std::{path::Path, time::Duration};

#[derive(serde::Deserialize)]
#[serde(deny_unknown_fields)]
struct Binding {
    sheet: String,
    pivot: String,
    catalog: String,
    statement: String,
    // Expected unique member names in each tuple, columns then rows.
    axes: [Vec<Vec<String>>; 2],
    row_labels: Vec<String>,
    column_labels: Vec<String>,
}

fn escape(s: &str) -> String {
    s.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

fn execute(url: &str, b: &Binding) -> Result<Vec<u8>, String> {
    let agent = ureq::Agent::config_builder()
        .timeout_global(Some(Duration::from_secs(15)))
        .max_redirects(0)
        .proxy(None)
        .build()
        .new_agent();
    let mut req = agent
        .post(url)
        .header("Content-Type", "text/xml; charset=utf-8")
        .header(
            "SOAPAction",
            r#""urn:schemas-microsoft-com:xml-analysis:Execute""#,
        );
    if let Some(t) = token(&agent, url)? {
        if !url.starts_with("https://") || t.is_empty() || !t.bytes().all(|c| c.is_ascii_graphic())
        {
            return Err("Invalid XMLA credentials".into());
        }
        req = req.header("Authorization", format!("Bearer {t}"));
    }
    let body = format!(
        r#"<Envelope xmlns="http://schemas.xmlsoap.org/soap/envelope/"><Body><Execute xmlns="urn:schemas-microsoft-com:xml-analysis"><Command><Statement>{}</Statement></Command><Properties><PropertyList><Catalog>{}</Catalog><Format>Multidimensional</Format><AxisFormat>TupleFormat</AxisFormat><Content>Data</Content></PropertyList></Properties></Execute></Body></Envelope>"#,
        escape(&b.statement),
        escape(&b.catalog)
    );
    let mut reply = req
        .send(body.as_bytes())
        .map_err(|_| "XMLA request failed")?;
    if reply.status().as_u16() != 200 {
        return Err("Unexpected XMLA response".into());
    }
    reply
        .body_mut()
        .with_config()
        .limit(4 * 1024 * 1024)
        .read_to_vec()
        .map_err(|_| "Invalid XMLA response".into())
}

fn cells(bytes: &[u8], b: &Binding) -> Result<Vec<Option<f64>>, String> {
    let doc = roxmltree::Document::parse_with_options(
        std::str::from_utf8(bytes).map_err(|_| "Invalid XMLA encoding")?,
        roxmltree::ParsingOptions {
            nodes_limit: 100000,
            ..Default::default()
        },
    )
    .map_err(|_| "Invalid XMLA XML")?;
    if doc
        .descendants()
        .any(|n| n.has_tag_name("Fault") || n.has_tag_name("Error"))
    {
        return Err("XMLA server error".into());
    }
    let root = doc
        .descendants()
        .find(|n| n.has_tag_name(("urn:schemas-microsoft-com:xml-analysis:mddataset", "root")))
        .ok_or("Missing multidimensional data")?;
    let axes = root
        .children()
        .find(|n| n.has_tag_name("Axes"))
        .ok_or("No axes")?;
    let mut seen = [false; 2];
    for axis in axes.children().filter(|n| n.has_tag_name("Axis")) {
        let i = match axis.attribute("name") {
            Some("Axis0") => 0,
            Some("Axis1") => 1,
            Some("SlicerAxis") => continue,
            _ => return Err("Unexpected axis".into()),
        };
        let tuples = axis
            .children()
            .find(|n| n.has_tag_name("Tuples"))
            .ok_or("Expected tuples")?;
        let actual: Vec<Vec<_>> = tuples
            .children()
            .filter(|n| n.has_tag_name("Tuple"))
            .map(|t| {
                t.children()
                    .filter(|n| n.has_tag_name("Member"))
                    .map(|m| {
                        m.children()
                            .find(|n| n.has_tag_name("UName"))
                            .and_then(|n| n.text())
                            .unwrap_or("")
                    })
                    .collect()
            })
            .collect();
        if seen[i] || actual != b.axes[i] || actual.iter().any(|v| v.is_empty() || v.contains(&""))
        {
            return Err("XMLA members changed".into());
        }
        seen[i] = true;
    }
    if seen != [true, true] {
        return Err("Missing axis".into());
    }
    let count = b.axes[0]
        .len()
        .checked_mul(b.axes[1].len())
        .filter(|n| (1..=65536).contains(n))
        .ok_or("Invalid cell count")?;
    let mut out = vec![None; count];
    let mut filled = vec![false; count];
    let data = root
        .children()
        .find(|n| n.has_tag_name("CellData"))
        .ok_or("Missing CellData")?;
    for cell in data.children().filter(|n| n.has_tag_name("Cell")) {
        let idx = cell
            .attribute("CellOrdinal")
            .and_then(|s| s.parse::<usize>().ok())
            .filter(|&n| n < count)
            .ok_or("Invalid ordinal")?;
        if filled[idx] {
            return Err("Duplicate ordinal".into());
        }
        filled[idx] = true;
        if let Some(v) = cell.children().find(|n| n.has_tag_name("Value")) {
            if matches!(
                v.attribute(("http://www.w3.org/2001/XMLSchema-instance", "nil")),
                Some("true" | "1")
            ) {
                continue;
            }
            out[idx] = Some(
                v.text()
                    .and_then(|s| s.parse::<f64>().ok())
                    .filter(|f| f.is_finite())
                    .ok_or("Invalid numeric cell")?,
            );
        }
    }
    Ok(out)
}

pub(in crate::vba_bridge) fn refresh(
    book: Option<&Path>,
    sheet: &str,
    old: &Sheet,
    index: usize,
    seq: usize,
) -> Result<Sheet, String> {
    let url = std::env::var("IBIS_VBA_WEB_URL").map_err(|_| "No XMLA endpoint")?;
    if !approved(book, &url) {
        return Err("Unapproved XMLA connection".into());
    }
    let spec = std::env::var("IBIS_VBA_XMLA_BINDING").map_err(|_| "No XMLA binding")?;
    let b: Binding = serde_json::from_str(&spec).map_err(|_| "Invalid XMLA configuration")?;
    let p = &old.pivots[index];
    let r = p
        .location
        .first_row
        .checked_add(p.first_data_row)
        .ok_or("Row overflow")?;
    let c = p
        .location
        .first_column
        .checked_add(p.first_data_col)
        .ok_or("Column overflow")?;
    let w = b.axes[0].len();
    let h = b.axes[1].len();
    if sheet != b.sheet
        || p.name != b.pivot
        || p.cube_fields.is_none()
        || b.statement.is_empty()
        || b.catalog.is_empty()
        || w == 0
        || h == 0
        || w.saturating_mul(h) > 65536
        || p.first_data_row == 0
        || p.first_data_col == 0
        || r.checked_add(h as u32 - 1) != Some(p.location.last_row)
        || c.checked_add(w as u32 - 1) != Some(p.location.last_column)
        || b.row_labels.len() != h
        || b.column_labels.len() != w
    {
        return Err("XMLA layout mismatch".into());
    }
    let mut next = old.clone();
    let mut targets = vec![None; h * w];
    let mut labels = std::collections::HashSet::new();
    for (i, cell) in old.cells.iter().enumerate() {
        let (y, x) = (cell.row, cell.column);
        if y > p.location.last_row || x > p.location.last_column {
            continue;
        }
        let expected = if y == r - 1 && x >= c {
            Some(&b.column_labels[(x - c) as usize])
        } else if x == c - 1 && y >= r {
            Some(&b.row_labels[(y - r) as usize])
        } else {
            None
        };
        if let Some(label) = expected {
            if &cell.text != label || !labels.insert((y, x)) {
                return Err("XMLA label mismatch".into());
            }
        }
        if y >= r
            && x >= c
            && (cell.formula.is_some()
                || targets[(y - r) as usize * w + (x - c) as usize]
                    .replace(i)
                    .is_some())
        {
            return Err("Unsafe XMLA target".into());
        }
    }
    if labels.len() != w + h || targets.contains(&None) {
        return Err("Incomplete XMLA range".into());
    }
    let values = CACHE.with_borrow_mut(|cache| {
        let data = response(
            cache.as_mut().ok_or("No macro session")?,
            seq,
            &format!("xmla:{url}"),
            &mut |_| execute(&url, &b),
        )?;
        cells(data, &b)
    })?;
    for (target, v) in targets.into_iter().zip(values) {
        let cell = &mut next.cells[target.ok_or("Missing target")?];
        cell.value = v.map_or(CellValue::Empty, CellValue::Number);
        cell.text = v.map(|n| n.to_string()).unwrap_or_default();
    }
    Ok(next)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn binding() -> Binding {
        Binding {
            sheet: "Source".into(),
            pivot: "CubeTest".into(),
            catalog: "Model".into(),
            statement: "SELECT [A]&[B]".into(),
            axes: [
                vec![vec!["[Amount]".into()]],
                vec![vec!["East".into()], vec!["West".into()]],
            ],
            row_labels: vec!["East".into(), "West".into()],
            column_labels: vec!["Amount".into()],
        }
    }
    const DATA: &str = r#"<root xmlns="urn:schemas-microsoft-com:xml-analysis:mddataset">
        <Axes><Axis name="Axis0"><Tuples><Tuple><Member><UName>[Amount]</UName></Member></Tuple></Tuples></Axis>
        <Axis name="Axis1"><Tuples><Tuple><Member><UName>East</UName></Member></Tuple>
        <Tuple><Member><UName>West</UName></Member></Tuple></Tuples></Axis></Axes>
        <CellData><Cell CellOrdinal="1"><Value>9.5</Value></Cell></CellData></root>"#;
    #[test]
    fn xmla_sparse_ordinals_and_invalid_data() {
        let b = binding();
        assert_eq!(cells(DATA.as_bytes(), &b).unwrap(), vec![None, Some(9.5)]);
        for bad in [
            DATA.replace("9.5", "NaN"),
            DATA.replace("West", "East"),
            DATA.replace("Ordinal=\"1", "Ordinal=\"2"),
            DATA.replace("</CellData>", r#"<Cell CellOrdinal="1"/></CellData>"#),
            DATA.replace("CellData", "Fault"),
        ] {
            assert!(cells(bad.as_bytes(), &b).is_err());
        }
        assert_eq!(escape(&b.statement), "SELECT [A]&amp;[B]");
    }
}
