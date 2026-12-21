// SPDX-License-Identifier: AGPL-3.0-only
// Copyright (c) ibis inc.
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.
//! Explicit chart-area, plot-area and text formatting, preserving the rest of each OOXML element.
use crate::Error;
use ibis_doc_model::{ChartFontSource, ChartText, Fill, Stroke};
use ibis_ooxml::{NodeId, XmlDocument};
fn ensure(doc: &mut XmlDocument, parent: NodeId, name: &str, before: &[&str]) -> NodeId {
    let local = name.rsplit(':').next().unwrap();
    if let Some(node) = doc.child(parent, local) {
        return node;
    }
    let node = doc.append_element(parent, name);
    doc.detach(node);
    let target = doc
        .elements(parent)
        .find(|&n| before.contains(&doc.local_name(n)));
    if let Some(target) = target {
        doc.insert_before(target, node);
    } else {
        let at = doc.children(parent).len();
        doc.insert(parent, at, node);
    }
    node
}
pub(crate) fn area(
    doc: &mut XmlDocument,
    parent: NodeId,
    fill: Option<&Fill>,
    stroke: Option<Option<&Stroke>>,
    c: &str,
    a: &str,
    before: &[&str],
) -> Result<(), Error> {
    ensure(doc, parent, &format!("{c}spPr"), before);
    if let Some(fill) = fill {
        super::pptx_chart::write_series_fill(doc, parent, fill, c, a)?;
    }
    if let Some(stroke) = stroke {
        super::pptx_chart::write_series_stroke(doc, parent, stroke, c, a)?;
    }
    Ok(())
}

pub(crate) fn gridlines(
    doc: &mut XmlDocument,
    parent: NodeId,
    old: Option<&Stroke>,
    stroke: &Stroke,
    c: &str,
    a: &str,
) -> Result<(), Error> {
    if old.is_none_or(|old| {
        old.color != stroke.color || old.fill != stroke.fill || old.width != stroke.width
    }) || doc.path(parent, &["spPr", "ln"]).is_none()
    {
        area(doc, parent, None, Some(Some(stroke)), c, a, &[])?;
    }
    let dash = super::pptx_new::dash_name(stroke);
    if old.and_then(super::pptx_new::dash_name) != dash {
        let line = doc
            .path(parent, &["spPr", "ln"])
            .ok_or_else(|| Error::new("グラフの目盛線"))?;
        let existing: Vec<_> = doc
            .elements(line)
            .filter(|&node| matches!(doc.local_name(node), "prstDash" | "custDash"))
            .collect();
        for node in existing {
            doc.detach(node);
        }
        if let Some(dash) = dash {
            let node = ensure(
                doc,
                line,
                &format!("{a}:prstDash"),
                &["round", "bevel", "miter", "headEnd", "tailEnd", "extLst"],
            );
            doc.set_attr(node, "val", dash);
        }
    }
    Ok(())
}

pub(crate) fn text(doc: &mut XmlDocument, parent: NodeId, style: &ChartText, c: &str, a: &str) {
    write_text(doc, parent, None, style, c, a);
}

pub(crate) fn update_text(
    doc: &mut XmlDocument,
    parent: NodeId,
    old: &ChartText,
    style: &ChartText,
    c: &str,
    a: &str,
) {
    write_text(doc, parent, Some(old), style, c, a);
}

fn write_text(
    doc: &mut XmlDocument,
    parent: NodeId,
    old: Option<&ChartText>,
    style: &ChartText,
    c: &str,
    a: &str,
) {
    let body = if let Some(rich) = doc.path(parent, &["tx", "rich"]) {
        rich
    } else {
        ensure(
            doc,
            parent,
            &format!("{c}txPr"),
            &[
                "crossAx",
                "crosses",
                "crossesAt",
                "crossBetween",
                "dLblPos",
                "showLegendKey",
                "showVal",
                "showCatName",
                "showSerName",
                "showPercent",
                "showBubbleSize",
                "extLst",
            ],
        )
    };
    ensure(doc, body, &format!("{a}:bodyPr"), &["lstStyle", "p"]);
    ensure(doc, body, &format!("{a}:lstStyle"), &["p"]);
    if doc.child(body, "p").is_none() {
        ensure(doc, body, &format!("{a}:p"), &[]);
    }
    let paragraphs: Vec<_> = doc.children_named(body, "p").collect();
    for p in paragraphs {
        let ppr = ensure(
            doc,
            p,
            &format!("{a}:pPr"),
            &["r", "br", "fld", "endParaRPr"],
        );
        ensure(doc, ppr, &format!("{a}:defRPr"), &["extLst"]);
    }
    let properties: Vec<_> = doc
        .descendants(body)
        .into_iter()
        .filter(|&n| matches!(doc.local_name(n), "rPr" | "defRPr" | "endParaRPr"))
        .collect();
    for props in properties {
        if old.is_none_or(|old| old.size != style.size) {
            doc.set_attr(props, "sz", &style.size.to_string());
        }
        if old.is_none_or(|old| old.bold != style.bold) {
            doc.set_attr(props, "b", if style.bold { "1" } else { "0" });
        }
        if old.is_none_or(|old| old.color != style.color) {
            if let Some(color) = style.color {
                super::pptx_chart::write_solid_fill(doc, props, color, a);
            } else {
                for n in doc
                    .elements(props)
                    .filter(|&n| matches!(doc.local_name(n), "solidFill" | "noFill" | "gradFill"))
                    .collect::<Vec<_>>()
                {
                    doc.detach(n);
                }
                ensure(
                    doc,
                    props,
                    &format!("{a}:noFill"),
                    &["latin", "ea", "cs", "extLst"],
                );
            }
        }
        for (kind, font, source) in [
            ("latin", &style.font, style.font_source),
            ("ea", &style.east_asian_font, style.east_asian_font_source),
        ] {
            match source {
                ChartFontSource::Direct => {
                    if let Some(font) = font {
                        let node = ensure(doc, props, &format!("{a}:{kind}"), &["extLst"]);
                        doc.set_attr(node, "typeface", font);
                    } else if let Some(node) = doc.child(props, kind) {
                        doc.detach(node);
                    }
                }
                ChartFontSource::Default => {
                    // Theme-inherited default: omit `<a:latin>`/`<a:ea>` so the chart follows
                    // destination theme changes (matching Office).
                    if let Some(node) = doc.child(props, kind) {
                        doc.detach(node);
                    }
                }
                slot => {
                    if let Some(token) = slot.theme_token() {
                        let node = ensure(doc, props, &format!("{a}:{kind}"), &["extLst"]);
                        doc.set_attr(node, "typeface", token);
                    }
                }
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::gridlines;
    use ibis_doc_model::{Color, LineDash, Rgb, Stroke};
    use ibis_ooxml::XmlDocument;

    #[test]
    fn gridline_color_preserves_a_custom_dash_until_the_dash_changes() {
        let mut doc = XmlDocument::parse(
            br#"<c:majorGridlines xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                <c:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="123456"/></a:solidFill>
                <a:custDash><a:ds d="150000" sp="100000"/></a:custDash></a:ln></c:spPr>
                </c:majorGridlines>"#,
        )
        .unwrap();
        let root = doc.root_element().unwrap();
        let line = doc.path(root, &["spPr", "ln"]).unwrap();
        let old = Stroke::solid(Color::opaque(Rgb(0x123456)), 12_700);
        let recolored = Stroke::solid(Color::opaque(Rgb(0xabcdef)), 12_700);
        gridlines(&mut doc, root, Some(&old), &recolored, "c:", "a").unwrap();
        assert!(doc.child(line, "custDash").is_some());
        let point = doc.path(line, &["solidFill", "srgbClr"]).unwrap();
        assert_eq!(doc.attr(point, "val"), Some("ABCDEF"));
        let mut dashed = recolored.clone();
        dashed.dashed = true;
        dashed.dash = LineDash::Dash;
        gridlines(&mut doc, root, Some(&recolored), &dashed, "c:", "a").unwrap();
        assert!(doc.child(line, "custDash").is_none());
        let dash = doc.child(line, "prstDash").unwrap();
        assert_eq!(doc.attr(dash, "val"), Some("dash"));
    }
}
