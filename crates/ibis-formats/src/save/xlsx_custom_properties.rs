// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{CustomProperty, CustomPropertyValue};
use ibis_ooxml::{Package, xml::Document};
use std::collections::{BTreeMap, BTreeSet};

use crate::Error;

const CUSTOM_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";
const TYPES_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
const SHELL_FORMAT_ID: &str = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}";

pub(super) fn save_workbook_custom_properties(
    package: &mut Package,
    old: &[CustomProperty],
    new: &[CustomProperty],
) -> Result<(), Error> {
    if old == new {
        return Ok(());
    }
    let mut changes = BTreeMap::new();
    for property in new {
        if changes
            .insert(property.name.to_lowercase(), property)
            .is_some()
        {
            return Err(Error::new("カスタム文書プロパティの名前が重複しています"));
        }
    }
    let part = package
        .relationships("")?
        .into_iter()
        .find(|rel| !rel.external && rel.kind.ends_with("/custom-properties"))
        .map_or_else(|| "docProps/custom.xml".into(), |rel| rel.target);
    if !package.contains(&part) {
        return crate::save::docx::write_custom_properties(package, new, false);
    }
    let mut xml = package.xml(&part)?;
    let root = xml
        .root_element()
        .filter(|&node| {
            xml.local_name(node) == "Properties" && xml.namespace(node) == Some(CUSTOM_NS)
        })
        .ok_or_else(|| Error::new("カスタム文書プロパティの XML が不正です"))?;
    let mut nodes = BTreeMap::new();
    let mut used_ids = BTreeSet::new();
    let mut last_id = 1i32;
    for node in xml.elements(root) {
        if xml.local_name(node) != "property" || xml.namespace(node) != Some(CUSTOM_NS) {
            continue;
        }
        let name = xml
            .attr(node, "name")
            .ok_or_else(|| Error::new("カスタム文書プロパティの名前がありません"))?;
        let id: i32 = xml
            .attr(node, "pid")
            .and_then(|pid| pid.parse().ok())
            .filter(|id| *id >= 2)
            .ok_or_else(|| Error::new("カスタム文書プロパティの ID が不正です"))?;
        if !used_ids.insert(id) {
            return Err(Error::new("カスタム文書プロパティの ID が重複しています"));
        }
        last_id = last_id.max(id);
        if nodes.insert(name.to_lowercase(), node).is_some() {
            return Err(Error::new("カスタム文書プロパティの名前が重複しています"));
        }
    }
    for property in old {
        let name = property.name.to_lowercase();
        let replacement = changes.remove(&name);
        if replacement == Some(property) {
            continue;
        }
        let node = nodes
            .get(&name)
            .copied()
            .ok_or_else(|| Error::new("元のカスタム文書プロパティが見つかりません"))?;
        if let Some(replacement) = replacement {
            if xml.attr(node, "linkTarget").is_some() {
                return Err(Error::new(
                    "リンクされたカスタム文書プロパティの更新には対応していません",
                ));
            }
            let values: Vec<_> = xml.elements(node).collect();
            let [child] = values.as_slice() else {
                return Err(Error::new("カスタム文書プロパティの値が不正です"));
            };
            if xml.namespace(*child) != Some(TYPES_NS)
                || !matches!(
                    xml.local_name(*child),
                    "bool" | "filetime" | "i4" | "lpstr" | "lpwstr" | "r8"
                )
            {
                return Err(Error::new(
                    "この形式のカスタム文書プロパティの更新には対応していません",
                ));
            }
            xml.set_attr(node, "name", &replacement.name);
            if property.value != replacement.value {
                xml.detach(*child);
                append_value(&mut xml, node, &replacement.value);
            }
        } else {
            xml.detach(node);
            nodes.remove(&name);
        }
    }
    let root_name = xml.name(root);
    let property_name = root_name.split_once(':').map_or_else(
        || "property".into(),
        |(prefix, _)| format!("{prefix}:property"),
    );
    // Iterate the model's ordered records rather than the lookup map.
    for property in new {
        let name = property.name.to_lowercase();
        if !changes.contains_key(&name) {
            continue;
        }
        if nodes.contains_key(&name) {
            return Err(Error::new("カスタム文書プロパティの名前が重複しています"));
        }
        last_id = last_id
            .checked_add(1)
            .ok_or_else(|| Error::new("カスタム文書プロパティの ID が上限に達しました"))?;
        let node = xml.append_element(root, &property_name);
        xml.set_attr(node, "pid", &last_id.to_string());
        xml.set_attr(node, "fmtid", SHELL_FORMAT_ID);
        xml.set_attr(node, "name", &property.name);
        append_value(&mut xml, node, &property.value);
        nodes.insert(name, node);
    }
    let desired: Vec<_> = new
        .iter()
        .map(|property| {
            nodes
                .get(&property.name.to_lowercase())
                .copied()
                .ok_or_else(|| Error::new("元のカスタム文書プロパティが見つかりません"))
        })
        .collect::<Result<_, _>>()?;
    let modeled: BTreeSet<_> = desired.iter().copied().collect();
    let current: Vec<_> = xml
        .children(root)
        .iter()
        .copied()
        .enumerate()
        .filter(|(_, node)| modeled.contains(node))
        .collect();
    if !current
        .iter()
        .map(|(_, node)| *node)
        .eq(desired.iter().copied())
    {
        for &(_, node) in &current {
            xml.detach(node);
        }
        for ((position, _), node) in current.into_iter().zip(desired) {
            xml.insert(root, position, node);
        }
    }
    package.set_xml(&part, xml);
    Ok(())
}

fn append_value(xml: &mut Document, node: ibis_ooxml::xml::NodeId, value: &CustomPropertyValue) {
    let (tag, text) = match value {
        CustomPropertyValue::Text(value) => ("lpwstr", value.as_str().into()),
        CustomPropertyValue::Number(value) => ("r8", value.as_str().into()),
        CustomPropertyValue::Integer(value) => ("i4", value.to_string()),
        CustomPropertyValue::Bool(value) => ("bool", if *value { "true" } else { "false" }.into()),
        CustomPropertyValue::DateTime(value) => ("filetime", value.as_str().into()),
    };
    let value = xml.append_element(node, &format!("vt:{tag}"));
    xml.set_attr(value, "xmlns:vt", TYPES_NS);
    xml.set_text(value, &text);
}
