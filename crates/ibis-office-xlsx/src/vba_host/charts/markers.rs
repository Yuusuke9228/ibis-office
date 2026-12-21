// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{
    ChartType, Fill, Marker, MarkerSource, MarkerSourceSymbol, MarkerSymbol, Series,
};
use ibis_vba::{HostError, Value};

use super::range_geometry_argument;

const AUTOMATIC: i32 = -4105;
const HIDDEN: i32 = -4142;
const DEFAULT_SIZE: u32 = 5;

const STYLES: [(&str, i32, MarkerSourceSymbol); 12] = [
    (
        "xlmarkerstyleautomatic",
        AUTOMATIC,
        MarkerSourceSymbol::Auto,
    ),
    ("xlmarkerstylecircle", 8, MarkerSourceSymbol::Circle),
    ("xlmarkerstyledash", -4115, MarkerSourceSymbol::Dash),
    ("xlmarkerstylediamond", 2, MarkerSourceSymbol::Diamond),
    ("xlmarkerstyledot", -4118, MarkerSourceSymbol::Dot),
    ("xlmarkerstylenone", HIDDEN, MarkerSourceSymbol::None),
    ("xlmarkerstylepicture", -4147, MarkerSourceSymbol::Picture),
    ("xlmarkerstyleplus", 9, MarkerSourceSymbol::Plus),
    ("xlmarkerstylesquare", 1, MarkerSourceSymbol::Square),
    ("xlmarkerstylestar", 5, MarkerSourceSymbol::Star),
    ("xlmarkerstyletriangle", 3, MarkerSourceSymbol::Triangle),
    ("xlmarkerstylex", -4168, MarkerSourceSymbol::Cross),
];

pub(super) fn constant(name: &str) -> Option<i32> {
    STYLES
        .iter()
        .find(|(symbol, _, _)| *symbol == name)
        .map(|(_, code, _)| *code)
}

pub(super) fn property(kind: ChartType, series: &Series, name: &str) -> Result<Value, HostError> {
    check_type(kind)?;
    let marker = series.marker.as_ref();
    let value = if name == "markersize" {
        marker.map_or(DEFAULT_SIZE, |marker| marker.size) as i32
    } else if let Some(marker) = marker {
        let source = marker.source.as_ref().map(|metadata| metadata.symbol);
        let symbol = source.flatten().unwrap_or(MarkerSourceSymbol::Auto);
        STYLES
            .iter()
            .find(|(_, _, native)| *native == symbol)
            .map_or(AUTOMATIC, |(_, code, _)| *code)
    } else {
        HIDDEN
    };
    Ok(Value::Long(value))
}

pub(super) fn set(
    kind: ChartType,
    series: &mut Series,
    name: &str,
    value: &Value,
) -> Result<(), HostError> {
    check_type(kind)?;
    let value = range_geometry_argument(Some(value))?
        .ok_or_else(|| HostError::new(1004, "A marker value is required"))?;
    let default_fill = match &series.fill {
        Fill::None => series
            .stroke
            .as_ref()
            .map_or(Fill::None, |stroke| Fill::Solid(stroke.color)),
        fill => fill.clone(),
    };
    let mut marker = series.marker.clone().unwrap_or(Marker { edge: Default::default(),
        source: Some(MarkerSource {
            symbol: Some(MarkerSourceSymbol::None),
            size: None,
        }),
        symbol: MarkerSymbol::None,
        size: DEFAULT_SIZE,
        fill: default_fill,
    });
    let source = marker.source.get_or_insert(MarkerSource {
        symbol: Some(MarkerSourceSymbol::Auto),
        size: None,
    });
    if name == "markersize" {
        if !(2..=72).contains(&value) {
            return Err(HostError::new(
                1004,
                "MarkerSize must be between 2 and 72 points",
            ));
        }
        marker.size = value as u32;
        source.size = Some(marker.size);
    } else {
        let symbol = STYLES
            .iter()
            .find(|(_, code, _)| i64::from(*code) == value)
            .map(|(_, _, native)| *native)
            .ok_or_else(|| HostError::new(1004, "Invalid MarkerStyle value"))?;
        if symbol == MarkerSourceSymbol::Picture && source.symbol != Some(symbol) {
            return Err(HostError::new(
                1004,
                "The series does not have a picture marker",
            ));
        }
        source.symbol = Some(symbol);
        marker.symbol = symbol.rendering_symbol();
    }
    series.marker = Some(marker);
    Ok(())
}

fn check_type(kind: ChartType) -> Result<(), HostError> {
    if kind.supports_markers() {
        Ok(())
    } else {
        Err(HostError::new(
            1004,
            "This chart type does not support series markers",
        ))
    }
}
