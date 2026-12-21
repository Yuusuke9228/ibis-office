// SPDX-License-Identifier: AGPL-3.0-only
// Copyright (c) ibis inc.
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.
//! Saving shapes added to or removed from a sheet: a text box, a shape, a
//! line or a picture added gets an anchor (`xdr:twoCellAnchor`, a picture's
//! `oneCell`) in the sheet's drawing, which is made when the sheet has none;
//! one removed (or a chart) loses its anchor.

use std::collections::{HashMap, HashSet};

use ibis_doc_model::{EmuRect, GroupMember, ShapeGroup, MediaFormat, MediaId, ObjectPlacement, Presentation, Shape, ShapeId, ShapeKind, Slide};
use ibis_ooxml::{NodeId, Package};

use super::{SourceMap, create_drawing, sheet_of, unsupported};
use crate::Error;
use super::super::pptx_new::{Prefixes, escape, shape_xml};

const REL_DRAWING: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";
const REL_IMAGE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
const ANCHORS: [&str; 3] = ["twoCellAnchor", "oneCellAnchor", "absoluteAnchor"];

fn addable(shape: &Shape) -> bool {
    matches!(shape.kind, ShapeKind::TextBox(_) | ShapeKind::Auto(_) | ShapeKind::Line(_) | ShapeKind::Picture(_))
}

/// The ids of the shapes added and removed (their changes are written here,
/// not compared with the file's); charts moved to another sheet (`moved`)
/// are written apart.
pub(super) fn write_shape_edits(package: &mut Package, original: &Package, map: &SourceMap, baseline: &Presentation, current: &Presentation, moved: &HashSet<ShapeId>, new_charts: &HashMap<ShapeId, super::super::NewChartEntry>, chart_data: &super::super::pptx_chart_data::ChartDataEdits) -> Result<HashSet<ShapeId>, Error> {
    let mut handled = HashSet::new();
    let Some(workbook) = current.workbook.as_deref() else { return Ok(handled) };
    let mut media: HashMap<MediaId, String> = HashMap::new();
    // The shapes added on every sheet first, then those removed: a chart cut and pasted (on this sheet or another) is a copy of
    // the part of the chart removed (`add_shape`), which is still there to copy.

    for new_slide in &current.slides {
        let Some(new_sheet) = sheet_of(new_slide) else { continue };
        let Some(old_slide) = baseline.slide(new_slide.id) else { continue };
        let is_floating = |s: &Shape| !matches!(s.kind, ShapeKind::Sheet(_)) && !moved.contains(&s.id);
        let added: Vec<&Shape> = new_slide.shapes.iter().filter(|s| is_floating(s) && !old_slide.shapes.iter().any(|o| o.id == s.id)).collect();
        let removed: Vec<&Shape> = old_slide.shapes.iter().filter(|s| is_floating(s) && !new_slide.shapes.iter().any(|n| n.id == s.id)).collect();
        let expected = old_slide.shapes.iter().filter(|shape| is_floating(shape) && new_slide.shape(shape.id).is_some())
            .map(|shape| shape.id).chain(added.iter().map(|shape| shape.id));
        let reordered = !expected.eq(new_slide.shapes.iter().filter(|shape| is_floating(shape)).map(|shape| shape.id));
        let write_groups = old_slide.groups.is_empty() && !new_slide.groups.is_empty();
        if added.is_empty() && removed.is_empty() && !reordered && !write_groups {
            continue;
        }
        let index = workbook.sheets.iter().position(|s| s.slide == Some(new_slide.id)).ok_or_else(|| unsupported("このシートの変更"))?;
        let sheet_part = map.sheet_parts.get(index).cloned().flatten().ok_or_else(|| unsupported("このシートの変更"))?;
        let mut retained_groups = HashSet::new();
        if !removed.is_empty() {
            fn collect_group_ids<'a>(group: &'a ShapeGroup, ids: &mut HashSet<&'a str>) {
                ids.insert(&group.native_id);
                for member in &group.children {
                    if let GroupMember::Group(group) = member {
                        collect_group_ids(group, ids);
                    }
                }
            }
            for group in &new_slide.groups {
                collect_group_ids(group, &mut retained_groups);
            }
        }
        for shape in &removed {
            match &shape.kind {
                // Slicers, timelines, and form controls are removed with their parts, apart.
                ShapeKind::Slicer(_) | ShapeKind::Timeline(_) | ShapeKind::Control(_) => {}
                ShapeKind::Chart(_) => {
                    let source = map.charts.iter().find(|s| s.shape == shape.id).ok_or_else(|| unsupported("このグラフの削除"))?;
                    remove_anchor(package, &source.drawing, source.frame_id.as_deref().unwrap_or(""), "graphicFrame", &retained_groups)?;
                    remove_chart_parts(package, &source.drawing, &source.chart)?;
                    handled.insert(shape.id);
                }
                _ => {
                    let source = map.shapes.iter().find(|s| s.shape == shape.id).ok_or_else(|| unsupported("この図形の削除"))?;
                    remove_anchor(package, &source.drawing, &source.c_nv_pr_id, "", &retained_groups)?;
                    handled.insert(shape.id);
                }
            }
        }
        let mut new_ids = HashMap::new();
        for shape in &added {
            if let ShapeKind::Slicer(slicer) = &shape.kind {
                // A slicer's parts: its anchor, its entry and its cache.
                super::slicers::add_slicer(package, map, &sheet_part, new_sheet, shape, slicer, current)?;
                handled.insert(shape.id);
                continue;
            }
            if let ShapeKind::Timeline(timeline) = &shape.kind {
                super::slicers::add_timeline(package, map, &sheet_part, new_sheet, shape, timeline, current)?;
                handled.insert(shape.id);
                continue;
            }
            if let ShapeKind::Control(control) = &shape.kind {
                super::add_control(package, &sheet_part, new_sheet, shape, control)?;
                handled.insert(shape.id);
                continue;
            }
            if !addable(shape) && !matches!(shape.kind, ShapeKind::Chart(_)) {
                return Err(unsupported("この種類の図形（グラフなど）の追加"));
            }
            let drawing = match package.relationships(&sheet_part)?.into_iter().find(|r| r.kind == REL_DRAWING && !r.external) {
                Some(rel) => rel.target_part(&sheet_part).ok_or_else(|| unsupported("シートの描画パート"))?,
                None => create_drawing(package, &sheet_part)?,
            };
            let id = add_shape(package, original, map, baseline, &drawing, new_sheet, shape, new_slide, current, &mut media, new_charts, chart_data)?;
            if reordered || write_groups {
                new_ids.insert(shape.id, (drawing, id.to_string()));
            }
            handled.insert(shape.id);
        }
        if reordered {
            let mut parts = HashMap::<String, HashMap<String, usize>>::new();
            for (position, shape) in new_slide.shapes.iter().enumerate().filter(|(_, shape)| is_floating(shape)) {
                let source = new_ids.get(&shape.id).map(|(drawing, id)| (drawing, id))
                    .or_else(|| map.shapes.iter().find(|source| source.shape == shape.id).map(|source| (&source.drawing, &source.c_nv_pr_id)))
                    .or_else(|| map.charts.iter().find(|source| source.shape == shape.id).and_then(|source| Some((&source.drawing, source.frame_id.as_ref()?))));
                if let Some((drawing, id)) = source {
                    parts.entry(drawing.clone()).or_default().insert(id.clone(), position);
                }
            }
            for (drawing, by_id) in parts {
                reorder_anchors(package, &drawing, &by_id)?;
            }
        }
        if write_groups {
            write_added_groups(package, new_sheet, new_slide, &new_ids)?;
        }
    }
    Ok(handled)
}

/// New groups are assembled from their serialized leaves so their picture and
/// chart relationships stay attached to the drawing.
fn write_added_groups(
    package: &mut Package,
    sheet: &ibis_doc_model::Sheet,
    slide: &Slide,
    ids: &HashMap<ShapeId, (String, String)>,
) -> Result<(), Error> {
    use ibis_ooxml::XmlDocument;

    let fail = || unsupported("この図形グループの複製");
    let leaves: Vec<_> = slide.groups.iter().flat_map(ShapeGroup::leaf_shape_ids).collect();
    let first = *leaves.first().ok_or_else(fail)?;
    let (drawing, _) = ids.get(&first).ok_or_else(fail)?;
    let document = package.xml_mut(drawing)?;
    let root = document.root_element().ok_or_else(fail)?;
    let prefixes = Prefixes::drawing(document, root);
    let mut next_id = document.descendants(root).into_iter()
        .filter(|&node| document.local_name(node) == "cNvPr")
        .filter_map(|node| document.attr(node, "id")?.parse::<u32>().ok()).max().unwrap_or(0);
    let anchors: HashMap<_, _> = document.elements(root).enumerate()
        .filter(|&(_, anchor)| ANCHORS.contains(&document.local_name(anchor)))
        .filter_map(|(order, anchor)| {
            let properties = document.descendants(anchor).into_iter()
                .find(|&node| document.local_name(node) == "cNvPr")?;
            Some((document.attr(properties, "id")?.to_owned(), (anchor, order)))
        }).collect();
    let anchor_by_shape: HashMap<_, _> = leaves.iter().map(|id| {
        let (_, native) = ids.get(id).filter(|(part, _)| part == drawing).ok_or_else(fail)?;
        let (anchor, order) = *anchors.get(native).ok_or_else(fail)?;
        let child = document.elements(anchor).find(|&node| {
            matches!(document.local_name(node), "sp" | "pic" | "cxnSp" | "graphicFrame" | "AlternateContent")
        }).ok_or_else(fail)?;
        Ok((*id, (anchor, child, order)))
    }).collect::<Result<_, Error>>()?;

    fn bounds(slide: &Slide, group: &ShapeGroup) -> Option<EmuRect> {
        let leaves = group.leaf_shape_ids();
        let mut frames = leaves.iter().map(|id| slide.shape(*id).map(super::worksheet_anchor_frame));
        let first = frames.next()??;
        frames.try_fold(first, |old, next| {
            let next = next?;
            let x = old.x.min(next.x);
            let y = old.y.min(next.y);
            Some(EmuRect::new(x, y, (old.x + old.width).max(next.x + next.width) - x,
                (old.y + old.height).max(next.y + next.height) - y))
        })
    }

    fn materialize(
        document: &mut XmlDocument, prefixes: &Prefixes, slide: &Slide, group: &ShapeGroup,
        anchors: &HashMap<ShapeId, (NodeId, NodeId, usize)>, next_id: &mut u32,
    ) -> Result<NodeId, Error> {
        let fail = || unsupported("この図形グループの複製");
        let frame = bounds(slide, group).ok_or_else(fail)?;
        *next_id = next_id.checked_add(1).ok_or_else(fail)?;
        let (p, a) = (&prefixes.p, &prefixes.a);
        let (x, y, w, h) = (frame.x, frame.y, frame.width.max(1), frame.height.max(1));
        // The child coordinate system matches sheet coordinates. The source
        // transforms have already been applied to the individual leaf frames.
        let soft_edge = group.soft_edge.map_or_else(String::new, |radius| {
            format!("<{a}effectLst><{a}softEdge rad=\"{radius}\"/></{a}effectLst>")
        });
        let group_node = prefixes.import(document, &format!(
            "<{p}grpSp><{p}nvGrpSpPr><{p}cNvPr id=\"{}\" name=\"{}\"/><{p}cNvGrpSpPr/></{p}nvGrpSpPr><{p}grpSpPr><{a}xfrm><{a}off x=\"{x}\" y=\"{y}\"/><{a}ext cx=\"{w}\" cy=\"{h}\"/><{a}chOff x=\"{x}\" y=\"{y}\"/><{a}chExt cx=\"{w}\" cy=\"{h}\"/></{a}xfrm>{soft_edge}</{p}grpSpPr></{p}grpSp>",
            *next_id, escape(&group.name),
        ))?;
        for member in &group.children {
            let child = match member {
                GroupMember::Shape(id) => {
                    let (_, child, _) = anchors.get(id).ok_or_else(fail)?;
                    document.detach(*child);
                    *child
                }
                GroupMember::Group(group) => materialize(document, prefixes, slide, group, anchors, next_id)?,
            };
            document.insert(group_node, document.children(group_node).len(), child);
        }
        Ok(group_node)
    }

    for group in &slide.groups {
        let leaves = group.leaf_shape_ids();
        let first = *leaves.first().ok_or_else(fail)?;
        let placement = slide.shape_placements.get(&first).copied().unwrap_or_default();
        let print = slide.shape_prints.get(&first).copied().unwrap_or(true);
        if leaves.iter().any(|id| slide.shape_placements.get(id).copied().unwrap_or_default() != placement
            || slide.shape_prints.get(id).copied().unwrap_or(true) != print)
        {
            return Err(fail());
        }
        let frame = bounds(slide, group).ok_or_else(fail)?;
        let xml = drawing_anchor_xml(sheet, &prefixes.p, frame, placement, false, "");
        let group_anchor = prefixes.import(document, &xml)?;
        let group_node = materialize(document, &prefixes, slide, group, &anchor_by_shape, &mut next_id)?;
        let client = document.child(group_anchor, "clientData").ok_or_else(fail)?;
        document.insert_before(client, group_node);
        if !print {
            document.set_attr(client, "fPrintsWithSheet", "0");
        }
        let first_anchor = leaves.iter().filter_map(|id| anchor_by_shape.get(id))
            .min_by_key(|(_, _, order)| *order).ok_or_else(fail)?.0;
        document.insert_before(first_anchor, group_anchor);
        for id in leaves {
            let (anchor, _, _) = anchor_by_shape.get(&id).ok_or_else(fail)?;
            document.detach(*anchor);
        }
    }
    Ok(())
}

fn reorder_anchors(package: &mut Package, drawing: &str, positions: &HashMap<String, usize>) -> Result<(), Error> {
    let document = package.xml_mut(drawing)?;
    let root = document.root_element().ok_or_else(|| Error::new("描画の XML が空です"))?;
    let mut matched: Vec<_> = document.children(root).iter().copied().enumerate()
        .filter(|&(_, node)| ANCHORS.contains(&document.local_name(node)))
        .filter_map(|(index, node)| {
            let properties = document.descendants(node).into_iter().find(|&child| document.local_name(child) == "cNvPr")?;
            let position = *positions.get(document.attr(properties, "id")?)?;
            Some((index, node, position))
        }).collect();
    let slots: Vec<_> = matched.iter().map(|&(index, _, _)| index).collect();
    for &(_, node, _) in &matched {
        document.detach(node);
    }
    matched.sort_unstable_by_key(|&(_, _, position)| position);
    for (index, (_, node, _)) in slots.into_iter().zip(matched) {
        document.insert(root, index, node);
    }
    Ok(())
}

/// The anchor holding the element with `cNvPr` id `id` (of local name
/// `kind` if given) detached.
fn remove_anchor(
    package: &mut Package, drawing: &str, id: &str, kind: &str, retained_groups: &HashSet<&str>,
) -> Result<(), Error> {
    let doc = package.xml_mut(drawing)?;
    let root = doc.root_element().ok_or_else(|| Error::new("描画の XML が空です"))?;
    let c_nv_pr = doc.descendants(root).into_iter().find(|&n| doc.local_name(n) == "cNvPr" && doc.attr(n, "id") == Some(id) && (kind.is_empty() || doc.parent(n).and_then(|p| doc.parent(p)).is_some_and(|f| doc.local_name(f) == kind)));
    let mut at = c_nv_pr;
    while let Some(n) = at {
        if let Some(group) = doc.parent(n).filter(|&parent| doc.local_name(parent) == "grpSp") {
            doc.detach(n);
            // Remove only now-empty groups. Preserve extension or fallback
            // children the model could not read.
            let mut node = group;
            while doc.elements(node).all(|child| matches!(doc.local_name(child), "nvGrpSpPr" | "grpSpPr")) {
                let native_id = doc.path(node, &["nvGrpSpPr", "cNvPr"])
                    .and_then(|properties| doc.attr(properties, "id"));
                if native_id.is_some_and(|id| retained_groups.contains(id)) {
                    break;
                }
                let Some(parent) = doc.parent(node) else { break };
                doc.detach(node);
                if ANCHORS.contains(&doc.local_name(parent)) {
                    doc.detach(parent);
                    break;
                }
                if doc.local_name(parent) != "grpSp" {
                    break;
                }
                node = parent;
            }
            return Ok(());
        }
        if ANCHORS.contains(&doc.local_name(n)) {
            doc.detach(n);
            return Ok(());
        }
        at = doc.parent(n);
    }
    Err(unsupported("削除する図形の位置"))
}

/// A removed chart's part, and the parts only it related to (its workbook,
/// style and colors), gone, with the drawing's relationship to it.
fn remove_chart_parts(package: &mut Package, drawing: &str, chart: &str) -> Result<(), Error> {
    let drawing_doc = package.xml(drawing)?;
    let live_ids: HashSet<_> = drawing_doc.root_element().into_iter()
        .flat_map(|root| drawing_doc.descendants(root))
        .filter_map(|node| drawing_doc.attr_local(node, "id").map(str::to_owned))
        .collect();
    let relationships: Vec<_> = package.relationships(drawing)?.into_iter()
        .filter(|rel| !rel.external && rel.target_part(drawing).as_deref() == Some(chart))
        .collect();
    let still_used_here = relationships.iter().any(|rel| live_ids.contains(rel.id.as_str()));
    for rel in relationships.iter().filter(|rel| !live_ids.contains(rel.id.as_str())) {
        package.remove_relationship(drawing, &rel.id)?;
    }
    let others = package.names().filter(|n| *n != drawing && n.ends_with(".rels")).map(str::to_string).collect::<Vec<_>>();
    let used_elsewhere = |package: &Package, part: &str, except: &str| -> bool {
        others.iter().filter(|r| r.as_str() != except).any(|rels| {
            let source = rels.replace("_rels/", "").trim_end_matches(".rels").to_string();
            package.relationships(&source).map(|v| v.iter().any(|r| r.target_part(&source).as_deref() == Some(part))).unwrap_or(false)
        })
    };
    let chart_rels = ibis_ooxml::package::relationships_part(chart);
    if still_used_here || used_elsewhere(package, chart, &ibis_ooxml::package::relationships_part(drawing)) {
        return Ok(());
    }
    for rel in package.relationships(chart)?.into_iter().filter(|r| !r.external) {
        if let Some(part) = rel.target_part(chart)
            && !used_elsewhere(package, &part, &chart_rels)
        {
            package.remove_override(&part)?;
            package.remove(&part);
        }
    }
    package.remove(&chart_rels);
    package.remove_override(chart)?;
    package.remove(chart);
    Ok(())
}


thread_local! {
    /// The charts of other workbooks this save put in (their parts), whose references are linked once the model's links are written.
    static FOREIGN_LINKS: std::cell::RefCell<Vec<(String, super::super::ForeignChart)>> = const { std::cell::RefCell::new(Vec::new()) };
}

/// Forgets the charts of other workbooks noted by a save that did not end.
pub(super) fn begin_foreign_links() {
    FOREIGN_LINKS.with(|l| l.borrow_mut().clear());
}

/// The references of the charts of other workbooks this save put in: to their files (`link_chart_refs`), after the model's own links.
pub(super) fn link_foreign_charts(package: &mut Package, workbook_part: &str, current: &ibis_doc_model::Presentation) -> Result<(), Error> {
    let charts = FOREIGN_LINKS.with(|l| std::mem::take(&mut *l.borrow_mut()));
    let has_sheet = |name: &str| current.slides.iter().any(|s| s.name.as_deref().is_some_and(|n| n.eq_ignore_ascii_case(name)));
    for (part, foreign) in charts {
        super::super::pptx_foreign::link_chart_refs(package, workbook_part, &part, &foreign, &has_sheet)?;
    }
    Ok(())
}

fn copy_sheet_chart(
    package: &mut Package,
    original: &Package,
    drawing: &str,
    from: &str,
    baseline: &ibis_doc_model::Chart,
    chart: &ibis_doc_model::Chart,
) -> Result<(String, bool), Error> {
    use crate::save::{pptx, pptx_chart_data, pptx_chart_ex, pptx_new_chart};

    let part = pptx::next_part_name(package, from);
    pptx::copy_part_tree(package, Some(original), from, &part)?;
    let target = pptx::relative(drawing, &part);
    if pptx_chart_ex::is_chart_ex(original, from) {
        super::write_chart_ex(package, &part, baseline, chart)?;
        let rel = package.add_relationship(drawing, pptx_new_chart::REL_CHART_EX, &target, false)?;
        return Ok((rel, true));
    }

    let mut before = baseline.clone();
    if pptx_chart_data::data_differs(baseline, chart) {
        if chart.is_pivot_chart() {
            pptx_chart_data::write_pivot_chart_series(package, &part, chart)?;
        } else {
            let refs = super::chart_refs_of(package, &part, chart)?;
            pptx_chart_data::write_sheet_chart_series(package, &part, Some(baseline), chart, &refs)?;
        }
        before.groups.clone_from(&chart.groups);
        before.cell_refs.clone_from(&chart.cell_refs);
    }
    if before != *chart {
        super::write_chart_settings(package, &part, &before, chart)?;
    }
    let rel = package.add_relationship(
        drawing, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart", &target, false,
    )?;
    Ok((rel, false))
}

fn add_shape(package: &mut Package, original: &Package, map: &SourceMap, baseline: &Presentation, drawing: &str, sheet: &ibis_doc_model::Sheet, shape: &Shape, slide: &Slide, current: &Presentation, media: &mut HashMap<MediaId, String>, new_charts: &HashMap<ShapeId, super::super::NewChartEntry>, chart_data: &super::super::pptx_chart_data::ChartDataEdits) -> Result<u32, Error> {
    // The relationship of a picture's image, or of a chart's part.
    let rel = match &shape.kind {
        ShapeKind::Chart(after) => {
            if let Some(foreign) = new_charts.get(&shape.id).and_then(|e| e.foreign.as_ref()) {
                // A chart of another file (GitHub issue #367): its part copied from there, with the changes made to the copy since.
                let part = super::super::pptx_foreign::foreign_chart_part(package, foreign, "xl")?;
                // Its references to sheets this workbook does not have: links to the file it came from, or the values they showed (after the
                // model's own links are written: `link_foreign_charts`).
                FOREIGN_LINKS.with(|l| l.borrow_mut().push((part.clone(), foreign.clone())));
                if foreign.chart != **after {
                    super::write_chart_settings(package, &part, &foreign.chart, after)?;
                }
                Some(package.add_relationship(drawing, super::super::pptx_new_chart::REL_CHART, &super::super::pptx::relative(drawing, &part), false)?)
            } else if let Some(original) = new_charts.get(&shape.id).and_then(|e| e.copy_of) {
                // A copy of a chart of the file: its part (and what only it relates to) copied, with the changes made to the copy since.
                let source = map.charts.iter().find(|c| c.shape == original).ok_or_else(|| unsupported("グラフの複製・貼り付け"))?;
                let kind = package.relationships(&source.drawing)?.into_iter().find(|r| !r.external && r.target_part(&source.drawing).as_deref() == Some(source.chart.as_str())).map(|r| r.kind).ok_or_else(|| unsupported("グラフの複製・貼り付け"))?;
                let part = super::super::pptx::copy_owned_part(package, &source.chart)?;
                let old = baseline.slides.iter().flat_map(|s| &s.shapes).find_map(|s| match &s.kind {
                    ShapeKind::Chart(c) if s.id == original => Some(c.clone()),
                    _ => None,
                });
                if let Some(old) = old
                    && *old != **after
                {
                    super::write_chart_settings(package, &part, &old, after)?;
                }
                Some(package.add_relationship(drawing, &kind, &super::super::pptx::relative(drawing, &part), false)?)
            } else if let Some(entry) = new_charts.get(&shape.id) {
                use crate::save::NewChartPart;

                let kind = match &entry.part {
                    NewChartPart::Template(kind) => *kind,
                    NewChartPart::CopiedSheet(from) => {
                        let baseline = entry.template.as_ref().ok_or_else(|| unsupported("コピー元のグラフ"))?;
                        let (rel, chart_ex) = copy_sheet_chart(package, original, drawing, from, baseline, after)?;
                        return add_anchor(package, drawing, sheet, shape, slide, Some(rel), chart_ex);
                    }
                };
                if kind.is_chart_ex() {
                    // A new kind (waterfall, histogram, Pareto, funnel): it reads the cells its references name.
                    let cells = ex_cells(current, &entry.refs, kind).ok_or_else(|| unsupported("このグラフのデータ"))?;
                    let (rel, part) = super::super::pptx_new_chart::add_sheet_chart_ex_part(package, drawing, kind, &cells)?;
                    if let Some(template) = &entry.template
                        && template != after.as_ref()
                    {
                        super::write_chart_ex(package, &part, template, after)?;
                    }
                    return add_anchor(package, drawing, sheet, shape, slide, Some(rel), true);
                }
                let (rel, part) = super::super::pptx_new_chart::add_sheet_chart_part(package, drawing, kind, entry.empty)?;
                if entry.empty {
                    clear_chart_template_data(package, &part)?;
                }
                if let Some(template) = &entry.template {
                    // Its series from the cells, then the rest of what was set since.
                    let refs = if after.cell_refs.is_empty() {
                        chart_data.get(&shape.id).and_then(|edits| edits.iter().rev().find(|(chart, _)| chart.groups == after.groups)).map(|(_, data)| data.series.clone()).unwrap_or_else(|| entry.refs.clone())
                    } else {
                        super::super::pptx_chart_data::refs_of(after)
                    };
                    let template_series: usize = template.groups.iter().map(|g| g.series.len()).sum();
                    let after_series: usize = after.groups.iter().map(|g| g.series.len()).sum();
                    let wrote_series = !refs.is_empty() || template_series != after_series;
                    if wrote_series {
                        super::super::pptx_chart_data::write_sheet_chart_series(package, &part, Some(template), after, &refs)?;
                    }
                    let base_groups: Vec<_> = template
                        .groups
                        .iter()
                        .zip(&after.groups)
                        .map(|(t_g, a_g)| ibis_doc_model::ChartGroup {
                            kind: t_g.kind,
                            three_d: t_g.three_d,
                            grouping: t_g.grouping,
                            line_markers: t_g.line_markers,
                            of_pie: t_g.of_pie.clone(),
                            axes: t_g.axes.clone(),
                            series: if wrote_series { a_g.series.clone() } else { t_g.series.clone() },
                        })
                        .collect();
                    let base = ibis_doc_model::Chart {
                        groups: if base_groups.len() == after.groups.len() { base_groups } else { template.groups.clone() },
                        ..template.clone()
                    };
                    if base != **after {
                        super::write_chart_settings(package, &part, &base, after)?;
                    }
                }
                Some(rel)
            } else if after.is_pivot_chart() {
                let (rel, part) = super::super::pptx_new_chart::add_sheet_chart_part(package, drawing, super::super::NewChartKind::ClusteredColumn, false)?;
                super::super::pptx_chart_data::write_pivot_chart_series(package, &part, after)?;
                let mut base = (**after).clone();
                base.style = None;
                base.pivot_source = None;
                base.title = None;
                base.legend = Some(ibis_doc_model::Legend {
                    side: ibis_doc_model::Side::Bottom,
                    source_position: Some(ibis_doc_model::LegendPosition::Bottom),
                    overlay: Some(false),
                    layout: None,
                    text: after.legend.as_ref().map(|l| l.text.clone()).unwrap_or_default(),
                    hidden: Vec::new(),
                });
                for g in &mut base.groups {
                    g.kind = ibis_doc_model::ChartType::Bar { horizontal: false, gap_width: 219, overlap: -27 };
                    g.grouping = ibis_doc_model::Grouping::Standard;
                    g.three_d = None;
                    for s in &mut g.series {
                        s.fill = ibis_doc_model::Fill::None;
                        s.stroke = None;
                        s.labels = None;
                        s.marker = None;
                        s.trendline = None;
                        s.error_bars = None;
                    }
                }
                if base != **after {
                    super::write_chart_settings(package, &part, &base, after)?;
                }
                Some(rel)
            } else {
                return Err(unsupported("グラフの複製・貼り付け"));
            }
        }
        ShapeKind::Picture(picture) => {
            let part = match media.get(&picture.media) {
                Some(p) => p.clone(),
                None => {
                    let part = write_image(package, current, picture.media)?;
                    media.insert(picture.media, part.clone());
                    part
                }
            };
            let target = super::super::pptx::relative(drawing, &part);
            Some(package.add_relationship(drawing, REL_IMAGE, &target, false)?)
        }
        _ => None,
    };
    add_anchor(package, drawing, sheet, shape, slide, rel, false)
}

fn clear_chart_template_data(package: &mut Package, part: &str) -> Result<(), Error> {
    let doc = package.xml_mut(part)?;
    let root = doc.root_element().ok_or_else(|| unsupported("このグラフの作成"))?;
    let chart = doc.child(root, "chart").ok_or_else(|| unsupported("このグラフの作成"))?;
    let plot = doc.child(chart, "plotArea").ok_or_else(|| unsupported("このグラフの作成"))?;
    let series: Vec<NodeId> = doc.elements(plot)
        .flat_map(|group| doc.elements(group))
        .filter(|&node| doc.local_name(node) == "ser")
        .collect();
    for node in series {
        doc.detach(node);
    }
    for label in ["title", "legend"] {
        if let Some(node) = doc.child(chart, label) {
            doc.detach(node);
        }
    }
    Ok(())
}

/// The cells a new chartEx chart reads: the first series' name, categories and values as the sheet holds them now.
fn ex_cells(current: &Presentation, refs: &[super::super::pptx_chart_data::SeriesRefs], kind: super::super::NewChartKind) -> Option<super::super::pptx_new_chart::ExCells> {
    use ibis_doc_model::CellValue;
    let Some(first) = refs.first() else {
        // Blank chartEx from an empty cell (K0236): match Excel 365's placeholder `<cx:f>_xlchart.v1.0</cx:f>` with zero cached points and no sheet cell reference.
        return Some(super::super::pptx_new_chart::ExCells {
            name: None,
            categories: None,
            values: ("_xlchart.v1.0".to_string(), Vec::new()),
            title: String::new(),
        });
    };
    let read = |reference: &str| -> Option<(String, Vec<CellValue>)> {
        let (sheet, range) = super::super::pptx_chart_data::parse_ref(reference)?;
        let model = super::super::pptx_chart_data::sheet_of(current, &sheet)?;
        let mut cells = Vec::new();
        for row in range.first_row..=range.last_row {
            for column in range.first_column..=range.last_column {
                cells.push(model.cell(row, column).map(|c| c.value.clone()).unwrap_or(CellValue::Empty));
            }
        }
        Some((reference.to_string(), cells))
    };
    let (values_ref, values) = read(first.values.as_deref()?)?;
    let text = |v: &CellValue| match v {
        CellValue::Text(t) => t.clone(),
        CellValue::Number(n) => ibis_calc::number_to_xml(*n),
        CellValue::Bool(b) => if *b { "TRUE".into() } else { "FALSE".into() },
        _ => String::new(),
    };
    let name = first.name.as_deref().and_then(read).map(|(r, v)| (r, v.first().map(text).unwrap_or_default()));
    let title = name.as_ref().map(|n| n.1.clone()).unwrap_or_default();
    // A histogram counts values only: no categories. A hierarchy (a treemap, a sunburst) has a column of
    // categories for each level, the finest level first.
    let categories = if kind == super::super::NewChartKind::Histogram {
        None
    } else {
        first.categories.as_deref().and_then(|reference| {
            let (sheet, range) = super::super::pptx_chart_data::parse_ref(reference)?;
            let model = super::super::pptx_chart_data::sheet_of(current, &sheet)?;
            let levels: Vec<Vec<String>> = (range.first_column..=range.last_column)
                .rev()
                .map(|column| (range.first_row..=range.last_row).map(|row| text(&model.cell(row, column).map(|c| c.value.clone()).unwrap_or(CellValue::Empty))).collect())
                .collect();
            Some((reference.to_string(), levels))
        })
    };
    Some(super::super::pptx_new_chart::ExCells {
        name,
        categories,
        values: (values_ref, values.iter().map(|v| if let CellValue::Number(n) = v { Some(*n) } else { None }).collect()),
        title,
    })
}

fn drawing_anchor_xml(
    sheet: &ibis_doc_model::Sheet, xdr: &str, frame: EmuRect, placement: ObjectPlacement,
    picture: bool, body: &str,
) -> String {
    let (xs, ys) = (sheet.column_offsets(), sheet.row_offsets());
    let cell = |offsets: &[i64], v: i64| -> (usize, i64) {
        let i = offsets.partition_point(|&o| o <= v).saturating_sub(1).min(offsets.len().saturating_sub(2));
        (i, v - offsets.get(i).copied().unwrap_or(0))
    };
    let ((c0, co0), (r0, ro0)) = (cell(&xs, frame.x), cell(&ys, frame.y));
    let ((c1, co1), (r1, ro1)) = (cell(&xs, frame.x + frame.width), cell(&ys, frame.y + frame.height));
    let corner = |name: &str, c: usize, co: i64, r: usize, ro: i64| format!("<{xdr}{name}><{xdr}col>{c}</{xdr}col><{xdr}colOff>{co}</{xdr}colOff><{xdr}row>{r}</{xdr}row><{xdr}rowOff>{ro}</{xdr}rowOff></{xdr}{name}>");
    match placement {
        ObjectPlacement::MoveOnly if picture => {
            format!("<{xdr}oneCellAnchor>{}<{xdr}ext cx=\"{}\" cy=\"{}\"/>{body}<{xdr}clientData/></{xdr}oneCellAnchor>", corner("from", c0, co0, r0, ro0), frame.width, frame.height)
        }
        ObjectPlacement::MoveOnly => {
            format!("<{xdr}twoCellAnchor editAs=\"oneCell\">{}{}{body}<{xdr}clientData/></{xdr}twoCellAnchor>", corner("from", c0, co0, r0, ro0), corner("to", c1, co1, r1, ro1))
        }
        ObjectPlacement::Free => {
            format!("<{xdr}absoluteAnchor><{xdr}pos x=\"{}\" y=\"{}\"/><{xdr}ext cx=\"{}\" cy=\"{}\"/>{body}<{xdr}clientData/></{xdr}absoluteAnchor>", frame.x, frame.y, frame.width, frame.height)
        }
        ObjectPlacement::MoveAndSize => {
            format!("<{xdr}twoCellAnchor editAs=\"twoCell\">{}{}{body}<{xdr}clientData/></{xdr}twoCellAnchor>", corner("from", c0, co0, r0, ro0), corner("to", c1, co1, r1, ro1))
        }
    }
}

/// A new shape's anchor in the sheet's drawing, at its frame: a chart (`ex`: a chartEx one, in its alternate-content
/// wrapper) or a picture or another shape, with the relationship `rel` it shows.
fn add_anchor(package: &mut Package, drawing: &str, sheet: &ibis_doc_model::Sheet, shape: &Shape, slide: &Slide, rel: Option<String>, ex: bool) -> Result<u32, Error> {
    use crate::save::pptx_links;

    let link = slide.shape_links.get(&shape.id);
    let mut links: Vec<_> = link.into_iter().cloned().collect();
    if let Some(body) = shape.text_body() {
        links.extend(body.paragraphs.iter().flat_map(|paragraph| &paragraph.runs)
            .filter_map(|run| run.style.link.clone()));
    }
    links.sort_by_key(|link| format!("{link:?}"));
    links.dedup();
    let link_ids = if links.is_empty() {
        HashMap::new()
    } else {
        let ids = pptx_links::link_rels(package, drawing, &links, &HashMap::new())?;
        if links.iter().any(|link| !ids.contains_key(link)) {
            return Err(unsupported("この図形のハイパーリンク"));
        }
        ids
    };
    let formula = slide.shape_formulas.get(&shape.id).map(String::as_str);
    let placement = slide.shape_placements.get(&shape.id).copied().unwrap_or(if matches!(shape.kind, ShapeKind::Picture(_)) {
        ObjectPlacement::MoveOnly
    } else {
        ObjectPlacement::MoveAndSize
    });
    let frame = shape.frame;
    let doc = package.xml_mut(drawing)?;
    let root = doc.root_element().ok_or_else(|| Error::new("描画の XML が空です"))?;
    let id = 1 + doc.descendants(root).into_iter().filter(|&n| doc.local_name(n) == "cNvPr").filter_map(|n| doc.attr(n, "id")?.parse::<u32>().ok()).max().unwrap_or(0);
    let x = Prefixes::drawing(doc, root);
    let xdr = x.p.clone();
    let (body, link_xml) = pptx_links::with_link_ids(link_ids, || {
        let body = match &shape.kind {
            ShapeKind::Chart(_) if ex => super::super::pptx_new_chart::frame_ex_sheet_xml(&x.p, &x.a, &x.r, id, &crate::chart_name(id - 1), rel.as_deref().unwrap_or("")),
            ShapeKind::Chart(_) => super::super::pptx_new_chart::frame_xml(&x.p, &x.a, &x.r, id, &crate::chart_name(id - 1), frame, rel.as_deref().unwrap_or("")),
            _ => shape_xml(&x, shape, id, rel.as_deref())?,
        };
        let tooltip = slide.shape_link_tooltips.get(&shape.id).map(String::as_str);
        Ok::<_, Error>((body, link.and_then(|link| pptx_links::hlink_xml(&x, link, tooltip))))
    })?;
    let body = body.replace(&format!("<{xdr}nvPr/>"), "");
    let body = if let Some(f) = formula {
        if matches!(shape.kind, ShapeKind::Picture(_)) {
            let f_tag = format!("<{xdr}f>{}</{xdr}f></{xdr}pic>", escape(f));
            body.replace(&format!("</{xdr}pic>"), &f_tag)
        } else {
            let f_tag = format!("<{xdr}f>{}</{xdr}f></{xdr}sp>", escape(f));
            body.replace(&format!("</{xdr}sp>"), &f_tag)
        }
    } else {
        body
    };
    let frame = if super::has_regular_anchor(shape) { super::worksheet_anchor_frame(shape) } else { frame };
    let anchor = drawing_anchor_xml(sheet, &xdr, frame, placement, matches!(shape.kind, ShapeKind::Picture(_)), &body);
    let node: NodeId = x.import(doc, &anchor)?;
    if let Some(properties) = doc.descendants(node).into_iter().find(|&n| doc.local_name(n) == "cNvPr") {
        // The shape's own name is kept (an ink stroke's `インク N` is what 「すべてのインクを消去」 finds again after the file is opened).
        if let Some(name) = slide.shape_names.get(&shape.id).filter(|name| !name.is_empty()) {
            doc.set_attr(properties, "name", name);
        }
        if let Some(alt) = slide.shape_alt_texts.get(&shape.id) {
            if !alt.title.is_empty() {
                doc.set_attr(properties, "title", &alt.title);
            }
            if !alt.description.is_empty() {
                doc.set_attr(properties, "descr", &alt.description);
            }
        }
        if let Some(xml) = link_xml {
            let link = x.import(doc, &xml)?;
            doc.insert(properties, 0, link);
        }
        if slide.decorative_shapes.contains(&shape.id) {
            let a = &x.a;
            let xml = format!("<{a}extLst><{a}ext uri=\"{{C183D7F6-B498-43B3-948B-1728B52AA6E4}}\"><adec:decorative xmlns:adec=\"http://schemas.microsoft.com/office/drawing/2016/11/main\" val=\"1\"/></{a}ext></{a}extLst>");
            let ext = x.import(doc, &xml)?;
            doc.insert(properties, doc.children(properties).len(), ext);
        }
        if slide.aspect_locked.contains(&shape.id) {
            super::super::pptx::write_aspect_lock(doc, properties, true);
        }
        if slide.hidden_shapes.contains(&shape.id) {
            doc.set_attr(properties, "hidden", "1");
        }
    }
    if slide.shape_prints.get(&shape.id) == Some(&false)
        && let Some(client_data) = doc.child(node, "clientData")
    {
        doc.set_attr(client_data, "fPrintsWithSheet", "0");
    }
    let count = doc.children(root).len();
    doc.insert(root, count, node);
    Ok(id)
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::{Command, Document, EmuRect, ShapeKind};

    use crate::{Kind, NewChartKind, SeriesRefs, blank_file, open};

    #[test]
    fn newly_added_charts_save_visibility_and_printing_on_their_first_save() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let shape = workbook.ids().new_shape_id();
        let frame = EmuRect::new(914_400, 457_200, 3_657_600, 1_828_800);
        let chart = opened.source.new_sheet_chart(
            workbook.presentation(),
            sheet,
            shape,
            frame,
            NewChartKind::ClusteredColumn,
            vec![SeriesRefs { values: Some("Sheet1!$A$1:$A$2".into()), ..Default::default() }],
        ).unwrap();
        workbook.execute(vec![
            Command::InsertShape { slide: sheet, shapes: vec![(1, chart)] },
            Command::SetShapeName { slide: sheet, shape, name: "Receipt amounts".into() },
            Command::SetShapeHidden { slide: sheet, shape, hidden: true },
            Command::SetShapePrint { slide: sheet, shape, print: false },
        ]).unwrap();

        let saved = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let reopened = open(saved).unwrap();
        let sheet = &reopened.presentation.slides[0];
        let reloaded = sheet.shapes.iter().find(|shape| matches!(shape.kind, ShapeKind::Chart(_))).unwrap();
        assert_eq!(reloaded.frame, frame);
        assert_eq!(sheet.shape_names.get(&reloaded.id).map(String::as_str), Some("Receipt amounts"));
        assert!(sheet.hidden_shapes.contains(&reloaded.id));
        assert_eq!(sheet.shape_prints.get(&reloaded.id), Some(&false));
        assert!(sheet.shown_shapes().all(|shape| shape.id != reloaded.id));
    }
}

/// The image of media `id` written as `xl/media/imageN.ext`.
pub(super) fn write_image(package: &mut Package, current: &Presentation, id: MediaId) -> Result<String, Error> {
    let m = current.media(id).ok_or_else(|| Error::new("画像のデータがありません"))?;
    let (ext, content_type) = match m.format {
        MediaFormat::Png => ("png", "image/png"),
        MediaFormat::Jpeg => ("jpeg", "image/jpeg"),
        MediaFormat::Gif => ("gif", "image/gif"),
        MediaFormat::Bmp => ("bmp", "image/bmp"),
        MediaFormat::Tiff => ("tiff", "image/tiff"),
        MediaFormat::Emf => ("emf", "image/x-emf"),
        MediaFormat::Wmf => ("wmf", "image/x-wmf"),
        MediaFormat::Svg => ("svg", "image/svg+xml"),
        _ => return Err(unsupported("この形式の画像の追加")),
    };
    let part = super::super::pptx::next_part_name(package, &format!("xl/media/image1.{ext}"));
    package.set_bytes(&part, m.data.clone());
    if package.content_type(&part)?.is_none() {
        super::super::pptx_shapes::add_default_content_type(package, ext, content_type)?;
    }
    Ok(part)
}
