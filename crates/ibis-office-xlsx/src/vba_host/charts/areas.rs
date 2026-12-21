// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{Color, Command, Fill, ShapeKind};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::super::range_format::{color_long, from_color_long};
use super::super::{APPLICATION_OBJECT, XL_CREATOR_CODE};
use super::{OBJECT_BASE, WorksheetHost, missing_chart};

const AREA_BASE: u64 = OBJECT_BASE + (1 << 45);

#[derive(Clone, Copy, PartialEq, Eq)]
pub(super) enum AreaPart {
    ChartArea,
    PlotArea,
    ChartInterior,
    PlotInterior,
}

impl AreaPart {
    const ALL: [Self; 4] = [
        Self::ChartArea,
        Self::PlotArea,
        Self::ChartInterior,
        Self::PlotInterior,
    ];

    pub(super) fn object_type(self) -> &'static str {
        match self {
            Self::ChartArea => "ChartArea",
            Self::PlotArea => "PlotArea",
            Self::ChartInterior | Self::PlotInterior => "Interior",
        }
    }

    pub(super) fn object(self, slot: u64) -> Value {
        Value::Object(ObjectHandle(
            AREA_BASE + slot * Self::ALL.len() as u64 + self as u64,
        ))
    }
}

impl WorksheetHost<'_> {
    pub(super) fn chart_area_identity(&self, object: ObjectHandle) -> Option<(u64, AreaPart)> {
        let offset = object.0.checked_sub(AREA_BASE)?;
        let slot = offset / AreaPart::ALL.len() as u64;
        self.ranges.charts.get(usize::try_from(slot).ok()?)?;
        Some((
            slot,
            AreaPart::ALL[(offset % AreaPart::ALL.len() as u64) as usize],
        ))
    }

    pub(super) fn chart_area_member(
        &self,
        (slot, part): (u64, AreaPart),
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if !args.is_empty() {
            return Err(HostError::new(
                450,
                "Chart area properties take no arguments",
            ));
        }
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        let value = match (part, name) {
            (_, "application") => Value::Object(APPLICATION_OBJECT),
            (_, "creator") => Value::Long(XL_CREATOR_CODE),
            (AreaPart::ChartArea | AreaPart::PlotArea, "parent") => {
                Value::Object(ObjectHandle(OBJECT_BASE + slot * 4 + 1))
            }
            (AreaPart::ChartArea, "interior") => AreaPart::ChartInterior.object(slot),
            (AreaPart::PlotArea, "interior") => AreaPart::PlotInterior.object(slot),
            (AreaPart::ChartInterior, "parent") => AreaPart::ChartArea.object(slot),
            (AreaPart::PlotInterior, "parent") => AreaPart::PlotArea.object(slot),
            (AreaPart::ChartInterior | AreaPart::PlotInterior, "color") => {
                let fill = if part == AreaPart::ChartInterior {
                    &chart.background
                } else {
                    &chart.plot_background
                };
                match fill {
                    Fill::Solid(color) => color_long(color.rgb),
                    _ => Value::Null,
                }
            }
            _ => return Ok(None),
        };
        Ok(Some(value))
    }

    pub(super) fn set_chart_area_member(
        &mut self,
        (slot, part): (u64, AreaPart),
        name: &str,
        args: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !args.is_empty() {
            return Err(HostError::new(
                450,
                "Chart area properties take no arguments",
            ));
        }
        if !matches!(
            (part, name),
            (AreaPart::ChartInterior | AreaPart::PlotInterior, "color")
        ) {
            return Err(HostError::new(438, "Unsupported chart area property"));
        }
        let (sheet, id) = self.ranges.charts[slot as usize];
        self.require_drawing_edit(sheet)?;
        let rgb = from_color_long(&value)?;
        let chart = self.chart_at_slot(slot).ok_or_else(missing_chart)?;
        if chart.ex.is_some() {
            return Err(HostError::new(
                445,
                "Chart area fill is unavailable for this chart type",
            ));
        }
        let mut updated = chart.clone();
        let fill = if part == AreaPart::ChartInterior {
            &mut updated.background
        } else {
            &mut updated.plot_background
        };
        let alpha = match fill {
            Fill::Solid(color) => color.alpha,
            _ => ibis_doc_model::Alpha::OPAQUE,
        };
        *fill = Fill::Solid(Color { rgb, alpha, theme: None });
        if updated == *chart {
            return Ok(());
        }
        self.write_drawing_command(Command::SetShapeKind {
            slide: sheet,
            shape: id,
            kind: Box::new(ShapeKind::Chart(Box::new(updated))),
        })
    }
}

#[cfg(test)]
mod tests {
    use std::sync::Arc;

    use ibis_doc_model::{Document, Fill, Rgb, ShapeKind};
    use ibis_formats::{Kind, blank_file, open};

    use super::super::super::WorkbookMacro;

    #[test]
    fn vba_embedded_chart_area_interiors_persist_independently() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let source = Arc::new(opened.source);
        let sheet = workbook.presentation().slides[0].id;
        let source_code = r#"
Sub Paint()
    Dim graph As Chart, outer As ChartArea, plot As PlotArea, inside As Interior
    Set graph = ActiveSheet.ChartObjects.Add(5, 10, 230, 125).Chart
    graph.HasTitle = True
    graph.ChartTitle.Text = "Monthly sales"
    Set outer = graph.ChartArea
    Set plot = graph.PlotArea
    Set inside = plot.Interior
    outer.Interior.Color = RGB(10, 20, 30)
    inside.Color = RGB(100, 120, 140)
    Debug.Print outer.Parent Is graph, plot.Parent Is graph, inside.Parent Is plot
    On Error Resume Next
    inside.Color = -1
    Debug.Print Err.Number
End Sub
Sub ReadPaint()
    With ActiveSheet.ChartObjects(1).Chart
        Debug.Print .ChartArea.Interior.Color, .PlotArea.Interior.Color, .ChartTitle.Text
    End With
End Sub
Sub RepaintOuter()
    ActiveSheet.ChartObjects(1).Chart.ChartArea.Interior.Color = RGB(25, 50, 75)
End Sub
"#;
        let mut runtime = WorkbookMacro::load(source_code).unwrap();
        runtime.set_workbook_source(Some(source.clone()));
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "Paint", &[])
                .unwrap()
                .immediate_output,
            ["True\tTrue\tTrue", "1004"],
        );
        assert!(workbook.undo());
        assert!(
            workbook.presentation().slides[0]
                .shapes
                .iter()
                .all(|shape| !matches!(shape.kind, ShapeKind::Chart(_)))
        );
        assert!(workbook.redo());
        let bytes = source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let reopened = open(bytes.clone()).unwrap();
        let mut workbook = Document::new(reopened.presentation);
        let slide = &workbook.presentation().slides[0];
        let chart = slide
            .shapes
            .iter()
            .find_map(|shape| match &shape.kind {
                ShapeKind::Chart(chart) => Some(chart),
                _ => None,
            })
            .unwrap();
        assert!(matches!(chart.background, Fill::Solid(color) if color.rgb == Rgb(0x0a141e)));
        assert!(matches!(chart.plot_background, Fill::Solid(color) if color.rgb == Rgb(0x64788c)));
        let sheet = slide.id;
        assert_eq!(
            runtime
                .invoke(&mut workbook, sheet, "ReadPaint", &[])
                .unwrap()
                .immediate_output,
            ["1971210\t9205860\tMonthly sales"],
        );

        let mut package = ibis_ooxml::Package::open(bytes).unwrap();
        let part = package
            .names()
            .find(|name| name.starts_with("xl/charts/chart") && name.ends_with(".xml"))
            .unwrap()
            .to_owned();
        let drawing = package.xml_mut(&part).unwrap();
        let properties = drawing
            .path(
                drawing.root_element().unwrap(),
                &["chart", "plotArea", "spPr"],
            )
            .unwrap();
        let solid = drawing.child(properties, "solidFill").unwrap();
        drawing.detach(solid);
        let gradient = drawing.append_element(properties, "a:gradFill");
        let stops = drawing.append_element(gradient, "a:gsLst");
        for (position, theme) in [("0", "accent2"), ("100000", "accent3")] {
            let point = drawing.append_element(stops, "a:gs");
            drawing.set_attr(point, "pos", position);
            let scheme = drawing.append_element(point, "a:schemeClr");
            drawing.set_attr(scheme, "val", theme);
        }
        let direction = drawing.append_element(gradient, "a:lin");
        drawing.set_attr(direction, "ang", "5400000");
        drawing.set_attr(direction, "scaled", "1");
        let reopened = open(package.save(Default::default()).unwrap()).unwrap();
        let mut workbook = Document::new(reopened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        runtime
            .invoke(&mut workbook, sheet, "RepaintOuter", &[])
            .unwrap();
        let bytes = reopened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let saved = ibis_ooxml::Package::open(bytes).unwrap();
        let drawing = saved.xml(&part).unwrap();
        let stops = drawing
            .path(
                drawing.root_element().unwrap(),
                &["chart", "plotArea", "spPr", "gradFill", "gsLst"],
            )
            .unwrap();
        let colors = drawing
            .elements(stops)
            .map(|stop| {
                drawing
                    .child(stop, "schemeClr")
                    .and_then(|node| drawing.attr(node, "val"))
                    .unwrap()
            })
            .collect::<Vec<_>>();
        assert_eq!(colors, ["accent2", "accent3"]);
    }
}
