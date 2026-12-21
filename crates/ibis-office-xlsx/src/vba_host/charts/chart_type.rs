// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{
    Chart, ChartEx, ChartType, Fill, Grouping, Marker, MarkerSymbol, OfPieKind, RadarStyle,
    chart::{MarkerSource, MarkerSourceSymbol},
};
use ibis_vba::{HostError, Value};

use crate::shell::chart_panel::{ChartPreset, chart_with_preset};

use super::range_geometry_argument;

const PRESETS: [(i32, ChartPreset); 13] = [
    (51, ChartPreset::Column),
    (52, ChartPreset::ColumnStacked),
    (53, ChartPreset::ColumnPercent),
    (57, ChartPreset::Bar),
    (58, ChartPreset::BarStacked),
    (59, ChartPreset::BarPercent),
    (4, ChartPreset::Line),
    (1, ChartPreset::Area),
    (76, ChartPreset::AreaStacked),
    (5, ChartPreset::Pie),
    (-4120, ChartPreset::Doughnut),
    (-4169, ChartPreset::Scatter),
    (15, ChartPreset::Bubble),
];

fn unsupported() -> HostError {
    HostError::new(1004, "The requested Excel chart type is unavailable")
}

fn synthesized_code(chart: &Chart) -> Option<i32> {
    let source = chart.ex_source.as_ref()?.0.xml();
    let xml = ibis_formats::ibis_ooxml::XmlDocument::parse(source.as_bytes()).ok()?;
    let root = xml.root_element()?;
    let region = xml.path(root, &["chart", "plotArea", "plotAreaRegion"])?;
    let mut layouts = xml
        .children_named(region, "series")
        .filter_map(|series| xml.attr(series, "layoutId"));
    let first = layouts.next()?;
    if first == "pareto" || layouts.any(|layout| layout == "paretoLine") {
        return Some(122);
    }
    match first {
        "clusteredColumn" => Some(118),
        "waterfall" => Some(119),
        "funnel" => Some(123),
        _ => None,
    }
}

pub(super) fn code(chart: &Chart) -> Result<i32, HostError> {
    if let Some(ex) = &chart.ex {
        return match ex {
            ChartEx::RegionMap(_) => Ok(140),
            ChartEx::Treemap { .. } => Ok(117),
            ChartEx::Sunburst(_) => Ok(120),
            ChartEx::Box { .. } => Ok(121),
            ChartEx::Synthesized { .. } => synthesized_code(chart).ok_or_else(unsupported),
        };
    }
    let group = match chart.groups.as_slice() {
        [group] => group,
        [] => return Err(unsupported()),
        _ => return Ok(-4152),
    };
    let stacked = |normal, stacked, percent| match group.grouping {
        Grouping::Standard => normal,
        Grouping::Stacked => stacked,
        Grouping::PercentStacked => percent,
    };
    let exploded = group.series.iter().any(|series| series.explosion != 0);
    let markers = group.series.is_empty() && group.line_markers == Some(true)
        || group.series.iter().any(|series| {
            series
                .marker
                .as_ref()
                .is_some_and(|marker| marker.symbol != MarkerSymbol::None)
        });
    let result = match (group.kind, group.three_d) {
        (
            ChartType::Bar {
                horizontal: false, ..
            },
            Some(view),
        ) => stacked(if view.series_in_depth { -4100 } else { 54 }, 55, 56),
        (
            ChartType::Bar {
                horizontal: true, ..
            },
            Some(_),
        ) => stacked(60, 61, 62),
        (ChartType::Line, Some(_)) => -4101,
        (ChartType::Area, Some(_)) => stacked(-4098, 78, 79),
        (ChartType::Pie { .. }, Some(_)) => {
            if exploded {
                70
            } else {
                -4102
            }
        }
        (ChartType::Line, None) if markers => stacked(65, 66, 67),
        (ChartType::Line, None) => stacked(4, 63, 64),
        (ChartType::Area, None) => stacked(1, 76, 77),
        (ChartType::Pie { .. }, None) if exploded => 69,
        (ChartType::Doughnut { .. }, None) if exploded => 80,
        (ChartType::Radar { style }, _) => match style {
            Some(RadarStyle::Marker) => 81,
            Some(RadarStyle::Filled) => 82,
            _ => -4151,
        },
        (
            ChartType::OfPie {
                kind: Some(OfPieKind::Pie),
            },
            _,
        ) => 68,
        (
            ChartType::OfPie {
                kind: Some(OfPieKind::Bar),
            },
            _,
        ) => 71,
        (ChartType::Scatter { smooth }, _) => {
            let has_line = group.series.iter().any(|series| series.stroke.is_some());
            match (smooth, has_line, markers) {
                (true, _, true) => 72,
                (true, _, false) => 73,
                (false, true, true) => 74,
                (false, true, false) => 75,
                (false, false, _) => -4169,
            }
        }
        (ChartType::Bubble { .. }, _) if group.series.iter().any(|series| series.bubble_3d) => 87,
        (ChartType::Stock { .. }, _) => match group.series.len() {
            3 => 88,
            4 => 89,
            _ => return Err(unsupported()),
        },
        (ChartType::Surface { is_3d, wireframe }, _) => match (is_3d, wireframe) {
            (true, false) => 83,
            (true, true) => 84,
            (false, false) => 85,
            (false, true) => 86,
        },
        _ => {
            let preset = ChartPreset::of(group.kind, group.grouping).ok_or_else(unsupported)?;
            PRESETS
                .iter()
                .find(|(_, candidate)| *candidate == preset)
                .map(|(code, _)| *code)
                .ok_or_else(unsupported)?
        }
    };
    Ok(result)
}

pub(super) fn set(chart: &Chart, value: &Value) -> Result<Option<Chart>, HostError> {
    let requested = range_geometry_argument(Some(value))?
        .and_then(|number| i32::try_from(number).ok())
        .ok_or_else(unsupported)?;
    if code(chart).is_ok_and(|current| current == requested) {
        return Ok(None);
    }
    if chart.ex.is_some() || chart.groups.iter().any(|group| group.three_d.is_some()) {
        return Err(unsupported());
    }
    let preset = match requested {
        63..=67 => ChartPreset::Line,
        77 => ChartPreset::AreaStacked,
        code => PRESETS
            .iter()
            .find(|(item, _)| *item == code)
            .map(|(_, preset)| *preset)
            .ok_or_else(unsupported)?,
    };
    let mut updated = chart_with_preset(chart.clone(), preset).map_err(|_| unsupported())?;
    let [group] = updated.groups.as_mut_slice() else {
        return Err(unsupported());
    };
    if preset == ChartPreset::Line {
        group.line_markers = Some(requested >= 65);
        group.grouping = match requested {
            63 | 66 => Grouping::Stacked,
            64 | 67 => Grouping::PercentStacked,
            _ => Grouping::Standard,
        };
        for series in &mut group.series {
            if requested >= 65 {
                if series
                    .marker
                    .as_ref()
                    .is_none_or(|marker| marker.symbol == MarkerSymbol::None)
                {
                    let fill = series
                        .stroke
                        .as_ref()
                        .map_or_else(|| series.fill.clone(), |line| Fill::Solid(line.color));
                    series.marker = Some(Marker { edge: Default::default(),
                        source: Some(MarkerSource {
                            symbol: Some(MarkerSourceSymbol::Circle),
                            size: Some(5),
                        }),
                        symbol: MarkerSymbol::Circle,
                        size: 5,
                        fill,
                    });
                }
            } else {
                series.marker = Some(Marker { edge: Default::default(),
                    source: Some(MarkerSource {
                        symbol: Some(MarkerSourceSymbol::None),
                        size: None,
                    }),
                    symbol: MarkerSymbol::None,
                    size: 5,
                    fill: Fill::None,
                });
            }
        }
    } else if requested == 77 {
        group.grouping = Grouping::PercentStacked;
    }
    if code(&updated)? != requested {
        return Err(unsupported());
    }
    Ok(Some(updated))
}
