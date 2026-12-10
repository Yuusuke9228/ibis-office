// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{Sheet, SheetComment, cell_name};
use ibis_ooxml::{NodeId, Package, XmlDocument};

use super::{
    MAIN_NS, REL_COMMENTS, REL_NS, REL_VML, ThreadDocumentUpdate, note_shape, unsupported,
};
use crate::Error;

const VML_NS: &str = "urn:schemas-microsoft-com:vml";
const EXCEL_VML_NS: &str = "urn:schemas-microsoft-com:office:excel";

pub(in crate::save) struct PlaceholderPatch {
    part: String,
    relationship: String,
    comments: Option<XmlDocument>,
    vml: Option<(String, XmlDocument)>,
}

impl PlaceholderPatch {
    pub(super) fn apply(self, package: &mut Package, sheet_part: &str) -> Result<(), Error> {
        if let Some(comments) = self.comments {
            package.set_xml(&self.part, comments);
        } else {
            package.remove(&self.part);
            package.remove_override(&self.part)?;
            package.remove_relationship(sheet_part, &self.relationship)?;
        }
        if let Some((target, vml)) = self.vml {
            package.set_xml(&target, vml);
        }
        Ok(())
    }
}

fn unavailable() -> Error {
    unsupported("スレッドコメントの互換性コメントの更新")
}

struct AnchorChange<'a> {
    note: &'a SheetComment,
    thread_id: &'a str,
    destination: Option<(u32, u32)>,
}

pub(in crate::save) fn patch(
    package: &Package,
    part: &str,
    baseline: &Sheet,
    updated: &Sheet,
    notes: &[SheetComment],
    updates: &[ThreadDocumentUpdate<'_>],
) -> Result<Option<PlaceholderPatch>, Error> {
    let changes: Vec<_> = updates
        .iter()
        .filter_map(|update| {
            let (thread, destination) = match update {
                ThreadDocumentUpdate::Remove(thread) => (*thread, None),
                ThreadDocumentUpdate::Move {
                    thread,
                    row,
                    column,
                } => (*thread, Some((*row, *column))),
                _ => return None,
            };
            let note = baseline.comment_at(thread.row, thread.column)?;
            Some((
                thread,
                AnchorChange {
                    note,
                    thread_id: &thread.id,
                    destination,
                },
            ))
        })
        .collect();
    if changes.is_empty() {
        return Ok(None);
    }
    if changes
        .iter()
        .any(|(thread, change)| !thread.matches_legacy_placeholder(change.note))
    {
        return Err(unavailable());
    }
    if !baseline
        .comments
        .iter()
        .filter_map(|note| {
            if let Some((_, change)) = changes.iter().find(|(_, change)| change.note == note) {
                return change.destination.map(|(row, column)| SheetComment {
                    row,
                    column,
                    ..note.clone()
                });
            }
            Some(note.clone())
        })
        .eq(notes.iter().cloned())
    {
        return Err(unavailable());
    }
    let relationships = package.relationships(part)?;
    let mut comments = relationships
        .iter()
        .filter(|relationship| !relationship.external && relationship.kind == REL_COMMENTS);
    let relationship = comments.next().ok_or_else(unavailable)?;
    if comments.next().is_some() {
        return Err(unavailable());
    }
    let target = relationship.target_part(part).ok_or_else(unavailable)?;
    let mut comments = package.xml(&target)?;
    let root = comments.root_element().ok_or_else(unavailable)?;
    if comments.namespace(root) != Some(MAIN_NS) || comments.local_name(root) != "comments" {
        return Err(unavailable());
    }
    let authors = comments.child(root, "authors").ok_or_else(unavailable)?;
    let authors: Vec<_> = comments.children_named(authors, "author").collect();
    let list = comments
        .child(root, "commentList")
        .ok_or_else(unavailable)?;
    let mut comment_updates = Vec::new();
    for (_, change) in &changes {
        let expected = change.note;
        let address = cell_name(expected.column, expected.row);
        let mut matching = comments
            .children_named(list, "comment")
            .filter(|&item| comments.attr(item, "ref") == Some(address.as_str()));
        let item = matching.next().ok_or_else(unavailable)?;
        let author = comments
            .attr(item, "authorId")
            .and_then(|id| id.parse::<usize>().ok())
            .and_then(|id| authors.get(id));
        if matching.next().is_some()
            || author
                .is_none_or(|&author| !comments.text(author).eq_ignore_ascii_case(&expected.author))
            || [
                comments.attr_local(item, "uid"),
                comments.attr(item, "guid"),
            ]
            .into_iter()
            .flatten()
            .any(|uid| !uid.eq_ignore_ascii_case(change.thread_id))
        {
            return Err(unavailable());
        }
        comment_updates.push((item, change.destination));
    }
    for (item, destination) in comment_updates {
        if let Some((row, column)) = destination {
            comments.set_attr(item, "ref", &cell_name(column, row));
        } else {
            comments.detach(item);
        }
    }
    let comments = if comments.children_named(list, "comment").next().is_some() {
        Some(comments)
    } else {
        if comments
            .elements(root)
            .any(|node| !matches!(comments.local_name(node), "authors" | "commentList"))
            || comments.elements(list).next().is_some()
        {
            return Err(unavailable());
        }
        None
    };
    let sheet = package.xml(part)?;
    let root = sheet.root_element().ok_or_else(unavailable)?;
    let vml = if let Some(drawing) = sheet.child(root, "legacyDrawing") {
        let id = sheet
            .attributes(drawing)
            .iter()
            .find_map(|attribute| {
                let (prefix, name) = attribute.name.split_once(':')?;
                (name == "id" && sheet.resolve_prefix(drawing, Some(prefix)) == Some(REL_NS))
                    .then_some(attribute.value.as_str())
            })
            .ok_or_else(unavailable)?;
        let target = relationships
            .iter()
            .find(|relationship| {
                relationship.id == id && relationship.kind == REL_VML && !relationship.external
            })
            .and_then(|relationship| relationship.target_part(part))
            .ok_or_else(unavailable)?;
        let mut vml = package.xml(&target)?;
        let root = vml.root_element().ok_or_else(unavailable)?;
        let mut shape_updates = Vec::new();
        for (_, change) in &changes {
            if let Some((shape, client)) = find_shape(&vml, root, change.note)? {
                shape_updates.push((shape, client, change));
            }
        }
        for (shape, client, change) in shape_updates {
            if let Some((row, column)) = change.destination {
                move_shape(&mut vml, shape, client, updated, change.note, row, column)?;
            } else {
                vml.detach(shape);
            }
        }
        Some((target, vml))
    } else {
        if changes.iter().any(|(_, change)| change.note.rect.is_some()) {
            return Err(unavailable());
        }
        None
    };
    Ok(Some(PlaceholderPatch {
        part: target,
        relationship: relationship.id.clone(),
        comments,
        vml,
    }))
}

fn find_shape(
    doc: &XmlDocument,
    root: NodeId,
    note: &SheetComment,
) -> Result<Option<(NodeId, NodeId)>, Error> {
    let coordinate = |client, name| {
        let node = doc.child(client, name)?;
        (doc.namespace(node) == Some(EXCEL_VML_NS))
            .then(|| doc.text(node).trim().parse::<u32>().ok())
            .flatten()
    };
    let mut shape = None;
    for candidate in doc.descendants(root) {
        if doc.local_name(candidate) != "shape" || doc.namespace(candidate) != Some(VML_NS) {
            continue;
        }
        let Some(client) = doc.child(candidate, "ClientData") else {
            continue;
        };
        if doc.namespace(client) == Some(EXCEL_VML_NS)
            && doc.attr(client, "ObjectType") == Some("Note")
            && coordinate(client, "Row") == Some(note.row)
            && coordinate(client, "Column") == Some(note.column)
        {
            if shape.is_some() {
                return Err(unavailable());
            }
            shape = Some((candidate, client));
        }
    }
    if shape.is_none() && note.rect.is_some() {
        return Err(unavailable());
    }
    Ok(shape)
}

fn move_shape(
    doc: &mut XmlDocument,
    shape: NodeId,
    client: NodeId,
    sheet: &Sheet,
    note: &SheetComment,
    row: u32,
    column: u32,
) -> Result<(), Error> {
    for (tag, value) in [("Row", row), ("Column", column)] {
        let node = doc.child(client, tag).ok_or_else(unavailable)?;
        doc.set_text(node, &value.to_string());
    }
    if let Some(rect) = note.rect {
        let geometry = note_shape(0, row, column, rect, sheet);
        if let Some(anchor) = doc.child(client, "Anchor") {
            let coordinates = geometry
                .split_once("<x:Anchor>")
                .and_then(|(_, tail)| tail.split_once("</x:Anchor>"))
                .ok_or_else(unavailable)?
                .0;
            doc.set_text(anchor, coordinates);
        }
        if let Some(style) = doc.attr(shape, "style") {
            let parts = style
                .split(';')
                .map(|part| {
                    let Some((key, _)) = part.split_once(':') else {
                        return part;
                    };
                    if !matches!(key.trim(), "margin-left" | "margin-top") {
                        return part;
                    }
                    geometry
                        .split(';')
                        .find(|replacement| {
                            replacement
                                .split_once(':')
                                .is_some_and(|(candidate, _)| candidate == key.trim())
                        })
                        .unwrap_or(part)
                })
                .collect::<Vec<_>>()
                .join(";");
            doc.set_attr(shape, "style", &parts);
        }
    }
    Ok(())
}
