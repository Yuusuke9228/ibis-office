// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::HashMap;

use ibis_doc_model::{
    EMU_PER_POINT, MediaFormat, MediaId, Presentation, sheet::SheetHeaderFooterPicture,
};
use ibis_ooxml::{Package, XmlDocument};

use crate::{
    Error, package,
    xml::{attr, child},
};

const REL_VML: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";
const REL_IMAGE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
const VML_NS: &str = "urn:schemas-microsoft-com:vml";
const OFFICE_NS: &str = "urn:schemas-microsoft-com:office:office";
const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SLOTS: [&str; 6] = ["LH", "CH", "RH", "LF", "CF", "RF"];

fn dimension(style: &str, key: &str) -> Option<i64> {
    let value = style
        .split(';')
        .filter_map(|rule| rule.split_once(':'))
        .find(|(name, _)| name.trim().eq_ignore_ascii_case(key))?
        .1
        .trim();
    let points = value.strip_suffix("pt")?.parse::<f64>().ok()?;
    let emu = (points * EMU_PER_POINT as f64).round();
    (emu.is_finite() && (0. ..=i32::MAX as f64).contains(&emu)).then_some(emu as i64)
}

pub(crate) fn read(
    package: &package::Package,
    sheet: roxmltree::Node<'_, '_>,
    relationships: &HashMap<String, package::Relationship>,
    current: &mut Presentation,
    media: &mut HashMap<String, (MediaId, MediaFormat)>,
) -> [Option<SheetHeaderFooterPicture>; 6] {
    let mut result = [const { None }; 6];
    let Some(fixed) = child(sheet, "legacyDrawingHF").and_then(|node| attr(node, "id")) else {
        return result;
    };
    let Some(part) = relationships
        .get(fixed)
        .filter(|rel| !rel.external && rel.kind == REL_VML)
    else {
        return result;
    };
    let Ok(xml) = package.read_xml(&part.target) else {
        return result;
    };
    let Ok(document) = roxmltree::Document::parse(&xml) else {
        return result;
    };
    let Ok(relationships) = package.relationships(&part.target) else {
        return result;
    };
    for node in document
        .descendants()
        .filter(|node| node.has_tag_name((VML_NS, "shape")))
    {
        let Some(slot) =
            attr(node, "id").and_then(|name| SLOTS.iter().position(|known| *known == name))
        else {
            continue;
        };
        let Some(style) = attr(node, "style") else {
            continue;
        };
        let (Some(width), Some(height)) = (dimension(style, "width"), dimension(style, "height"))
        else {
            continue;
        };
        let Some(rid) = child(node, "imagedata")
            .and_then(|image| attr(image, "relid").or_else(|| attr(image, "id")))
        else {
            continue;
        };
        let Some(rel) = relationships
            .get(rid)
            .filter(|rel| !rel.external && rel.kind == REL_IMAGE)
        else {
            continue;
        };
        let (id, _) = if let Some(existing) = media.get(&rel.target) {
            *existing
        } else {
            let Ok(bytes) = package.read(&rel.target) else {
                continue;
            };
            let format =
                MediaFormat::sniff(&bytes).unwrap_or_else(|| MediaFormat::from_path(&rel.target));
            let id = current.add_media(format, bytes);
            media.insert(rel.target.clone(), (id, format));
            (id, format)
        };
        result[slot] = Some(SheetHeaderFooterPicture {
            media: id,
            width,
            height,
            lock_aspect_ratio: child(node, "lock")
                .and_then(|lock| attr(lock, "aspectratio"))
                .is_some_and(|value| matches!(value, "t" | "true" | "1")),
            filename: None,
        });
    }
    result
}

pub(super) fn write(
    package: &mut Package,
    sheet: &str,
    current: &Presentation,
    old: &[Option<SheetHeaderFooterPicture>; 6],
    new: &[Option<SheetHeaderFooterPicture>; 6],
) -> Result<(), Error> {
    let existing = {
        let doc = package.xml(sheet)?;
        let root = doc
            .root_element()
            .ok_or_else(|| Error::new("シートの XML が空です"))?;
        doc.child(root, "legacyDrawingHF")
            .and_then(|node| doc.attr_local(node, "id"))
            .map(str::to_owned)
    };
    let (part, mut drawing) = if let Some(id) = existing {
        let part = package
            .relationships(sheet)?
            .into_iter()
            .find(|rel| rel.id == id && rel.kind == REL_VML && !rel.external)
            .ok_or_else(|| Error::new("ヘッダー画像の VML 参照が不正です"))?
            .target;
        let drawing = package.xml(&part)?;
        (part, drawing)
    } else {
        if new.iter().all(Option::is_none) {
            return Ok(());
        }
        let part = super::super::pptx::next_part_name(package, "xl/drawings/vmlDrawing1.vml");
        super::super::pptx_shapes::add_default_content_type(
            package,
            "vml",
            "application/vnd.openxmlformats-officedocument.vmlDrawing",
        )?;
        let id = package.add_relationship(
            sheet,
            REL_VML,
            &super::relative_target(sheet, &part),
            false,
        )?;
        let doc = package.xml_mut(sheet)?;
        let root = doc
            .root_element()
            .ok_or_else(|| Error::new("シートの XML が空です"))?;
        let sibling = doc.elements(root).find(|&node| {
            matches!(
                doc.local_name(node),
                "picture" | "oleObjects" | "controls" | "webPublishItems" | "tableParts" | "extLst"
            )
        });
        let element = doc.append_element(root, "legacyDrawingHF");
        doc.set_attr(element, "xmlns:r", REL_NS);
        doc.set_attr(element, "r:id", &id);
        if let Some(sibling) = sibling {
            doc.insert_before(sibling, element);
        }
        let drawing = XmlDocument::parse(format!(
            r#"<xml xmlns:v="{VML_NS}" xmlns:o="{OFFICE_NS}"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" filled="f" stroked="f" path="m,l,21600r21600,l21600,xe"><v:path o:connecttype="rect"/></v:shapetype></xml>"#
        ).as_bytes()).map_err(|error| Error::new(error.to_string()))?;
        (part, drawing)
    };
    let root = drawing
        .root_element()
        .ok_or_else(|| Error::new("ヘッダー画像の VML が空です"))?;
    drawing.set_attr(root, "xmlns:v", VML_NS);
    drawing.set_attr(root, "xmlns:o", OFFICE_NS);
    for (index, slot) in SLOTS
        .iter()
        .enumerate()
        .filter(|(index, _)| old[*index] != new[*index])
    {
        let shape = drawing.elements(root).find(|&node| {
            drawing.local_name(node) == "shape" && drawing.attr_local(node, "id") == Some(*slot)
        });
        let Some(picture) = &new[index] else {
            if let Some(shape) = shape {
                drawing.detach(shape);
            }
            continue;
        };
        let shape = shape.unwrap_or_else(|| {
            let node = drawing.append_element(root, "v:shape");
            drawing.set_attr(node, "id", slot);
            drawing.set_attr(node, "type", "#_x0000_t75");
            node
        });
        let previous_style = drawing
            .attr_local(shape, "style")
            .unwrap_or("position:absolute")
            .to_owned();
        let other: Vec<_> = previous_style
            .split(';')
            .filter(|rule| {
                !rule.is_empty()
                    && !rule.split_once(':').is_some_and(|(name, _)| {
                        name.trim().eq_ignore_ascii_case("width")
                            || name.trim().eq_ignore_ascii_case("height")
                    })
            })
            .collect();
        drawing.set_attr(
            shape,
            "style",
            &format!(
                "{};width:{:.6}pt;height:{:.6}pt",
                other.join(";"),
                picture.width as f64 / EMU_PER_POINT as f64,
                picture.height as f64 / EMU_PER_POINT as f64,
            ),
        );
        if old[index]
            .as_ref()
            .is_some_and(|previous| previous.lock_aspect_ratio)
            != picture.lock_aspect_ratio
        {
            let lock = drawing
                .child(shape, "lock")
                .unwrap_or_else(|| drawing.append_element(shape, "o:lock"));
            drawing.set_attr(lock, "v:ext", "edit");
            drawing.set_attr(
                lock,
                "aspectratio",
                if picture.lock_aspect_ratio { "t" } else { "f" },
            );
        }
        if old[index]
            .as_ref()
            .is_none_or(|previous| previous.media != picture.media)
        {
            let asset = super::shape_edits::write_image(package, current, picture.media)?;
            let id = package.add_relationship(
                &part,
                REL_IMAGE,
                &super::relative_target(&part, &asset),
                false,
            )?;
            let image = drawing
                .child(shape, "imagedata")
                .unwrap_or_else(|| drawing.append_element(shape, "v:imagedata"));
            drawing.set_attr(image, "o:relid", &id);
        }
    }
    package.set_xml(&part, drawing);
    Ok(())
}
