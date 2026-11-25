// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{Sheet, SheetComment, ThreadedComment, cell_name};
use ibis_ooxml::{Package, XmlDocument};

use super::{MAIN_NS, REL_COMMENTS, REL_NS, REL_VML, ThreadDocumentUpdate, unsupported};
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
    unsupported("スレッドコメントの互換性コメントの削除")
}

pub(in crate::save) fn patch(
    package: &Package,
    part: &str,
    baseline: &Sheet,
    notes: &[SheetComment],
    updates: &[ThreadDocumentUpdate<'_>],
) -> Result<Option<PlaceholderPatch>, Error> {
    let removed: Vec<_> = updates
        .iter()
        .filter_map(|update| match update {
            ThreadDocumentUpdate::Remove(thread) => baseline
                .comment_at(thread.row, thread.column)
                .map(|note| (*thread, note)),
            _ => None,
        })
        .collect();
    if removed.is_empty() {
        return Ok(None);
    }
    if !baseline
        .comments
        .iter()
        .filter(|&note| !removed.iter().any(|(_, deleted)| note == *deleted))
        .eq(notes)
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
    for (thread, expected) in &removed {
        let address = cell_name(thread.column, thread.row);
        let mut matching = comments
            .children_named(list, "comment")
            .filter(|&item| comments.attr(item, "ref") == Some(address.as_str()));
        let item = matching.next().ok_or_else(unavailable)?;
        let author = comments
            .attr(item, "authorId")
            .and_then(|id| id.parse::<usize>().ok())
            .and_then(|id| authors.get(id));
        if matching.next().is_some()
            || !thread.matches_legacy_placeholder(expected)
            || author
                .is_none_or(|&author| !comments.text(author).eq_ignore_ascii_case(&expected.author))
            || [
                comments.attr_local(item, "uid"),
                comments.attr(item, "guid"),
            ]
            .into_iter()
            .flatten()
            .any(|uid| !uid.eq_ignore_ascii_case(&thread.id))
        {
            return Err(unavailable());
        }
        drop(matching);
        comments.detach(item);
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
        for (thread, note) in &removed {
            detach_shape(&mut vml, root, thread, note.rect.is_some())?;
        }
        Some((target, vml))
    } else {
        if removed.iter().any(|(_, note)| note.rect.is_some()) {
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

fn detach_shape(
    doc: &mut XmlDocument,
    root: ibis_ooxml::NodeId,
    thread: &ThreadedComment,
    expected_shape: bool,
) -> Result<(), Error> {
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
            && coordinate(client, "Row") == Some(thread.row)
            && coordinate(client, "Column") == Some(thread.column)
        {
            if shape.is_some() {
                return Err(unavailable());
            }
            shape = Some(candidate);
        }
    }
    if let Some(shape) = shape {
        doc.detach(shape);
    } else if expected_shape {
        return Err(unavailable());
    }
    Ok(())
}
