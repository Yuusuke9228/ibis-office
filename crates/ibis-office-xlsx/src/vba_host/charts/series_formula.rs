// SPDX-License-Identifier: AGPL-3.0-only

use ibis_calc::formula::{AreaRef, Expr, parse};
use ibis_doc_model::{
    CategoryLiterals, ChartType, Number, Presentation, Series, SeriesCells, SlideId,
};
use ibis_vba::{HostError, Value, VbaArray};

use super::{
    MAX_RANGE_INSPECT_CELLS, literal_category_points, numeric_points, range_count,
    series_title_reference,
};

fn invalid() -> HostError {
    HostError::new(1004, "Invalid chart series formula")
}

pub(super) fn local_name(letters: [char; 2]) -> &'static str {
    match letters {
        ['L', 'C'] => "SERIE",
        ['Z', 'S'] => "DATENREIHE",
        _ => "SERIES",
    }
}

fn text_literal(text: &str) -> String {
    format!("\"{}\"", text.replace('"', "\"\""))
}

fn array_literal(items: impl Iterator<Item = String>) -> String {
    let values = items.collect::<Vec<_>>();
    if values.is_empty() {
        String::new()
    } else {
        format!("{{{}}}", values.join(","))
    }
}

fn number_literals(points: &[Option<Number>]) -> String {
    array_literal(points.iter().map(|point| {
        point.map_or_else(|| "#N/A".into(), |point| ibis_calc::number_to_xml(point.0))
    }))
}

pub(super) fn read(
    series: &Series,
    references: Option<&SeriesCells>,
    kind: ChartType,
    order: usize,
    name: &str,
) -> String {
    let title = references
        .and_then(|refs| refs.name.clone())
        .unwrap_or_else(|| {
            if series.name.is_empty() {
                String::new()
            } else {
                text_literal(&series.name)
            }
        });
    let categories = references
        .and_then(|refs| refs.categories.clone())
        .unwrap_or_else(|| {
            if matches!(kind, ChartType::Scatter { .. } | ChartType::Bubble { .. })
                && !series.x_values.is_empty()
            {
                number_literals(&series.x_values)
            } else if let Some(CategoryLiterals::Numbers { values, .. }) =
                &series.literal_categories
            {
                number_literals(values)
            } else {
                array_literal(series.categories.iter().map(|value| text_literal(value)))
            }
        });
    let values = references
        .and_then(|refs| refs.values.clone())
        .unwrap_or_else(|| number_literals(&series.values));
    let sizes = if matches!(kind, ChartType::Bubble { .. }) {
        let points = references
            .and_then(|refs| refs.sizes.clone())
            .unwrap_or_else(|| number_literals(&series.bubble_sizes));
        format!(",{points}")
    } else {
        String::new()
    };
    format!("={name}({title},{categories},{values},{order}{sizes})")
}

fn data_reference(
    book: &Presentation,
    owner: SlideId,
    area: &AreaRef,
) -> Result<String, HostError> {
    if area.whole_columns || area.whole_rows {
        return Err(invalid());
    }
    let range = super::super::corners(
        area.start.row,
        area.start.column,
        area.end.row,
        area.end.column,
    );
    if (range.first_row != range.last_row && range.first_column != range.last_column)
        || range_count(range) > MAX_RANGE_INSPECT_CELLS
    {
        return Err(invalid());
    }
    let name = if let Some(sheet) = &area.sheet {
        if sheet.book.is_some() || sheet.path.is_some() || sheet.last.is_some() {
            return Err(invalid());
        }
        &sheet.first
    } else {
        ibis_doc_model::sheet_calc::worksheet_tabs(book)
            .find_map(|(sheet, name)| (sheet == Some(owner)).then_some(name))
            .ok_or_else(invalid)?
    };
    let quoted = ibis_formats::quote_sheet(name);
    ibis_formats::sheet_of(book, &quoted).ok_or_else(invalid)?;
    Ok(ibis_formats::format_ref(&quoted, range))
}

fn name_reference(
    book: &Presentation,
    scope: Option<&ibis_calc::formula::SheetRef>,
    name: &str,
) -> Result<(String, ibis_doc_model::CellRange), HostError> {
    let scope = scope.filter(|sheet| {
        sheet.book.is_none() && sheet.path.is_none() && sheet.last.is_none()
    }).ok_or_else(invalid)?;
    let quoted = ibis_formats::quote_sheet(&scope.first);
    let reference = format!("{quoted}!{name}");
    let (_, range, actual_name) = ibis_doc_model::chart_refresh::resolve_series_name(
        book.workbook.as_deref().ok_or_else(invalid)?, &reference,
    ).ok_or_else(invalid)?;
    if (range.first_row != range.last_row && range.first_column != range.last_column)
        || range_count(range) > MAX_RANGE_INSPECT_CELLS
    {
        return Err(invalid());
    }
    Ok((format!("{quoted}!{actual_name}"), range))
}

fn scalar(expr: Expr) -> Result<Value, HostError> {
    match expr {
        Expr::Text(value) => Ok(Value::Text(value)),
        Expr::Number(value) => Ok(Value::Double(value)),
        Expr::Neg(value) => match *value {
            Expr::Number(value) => Ok(Value::Double(-value)),
            _ => Err(invalid()),
        },
        Expr::Error(ibis_calc::value::CellError::NA) | Expr::Missing => Ok(Value::Empty),
        _ => Err(invalid()),
    }
}

enum Data {
    Missing,
    Cells(String),
    Literal(VbaArray),
}

fn data(book: &Presentation, owner: SlideId, expr: Expr) -> Result<Data, HostError> {
    let (count, points) = match expr {
        Expr::Missing => return Ok(Data::Missing),
        Expr::Ref(area) => return data_reference(book, owner, &area).map(Data::Cells),
        Expr::Name { sheet, name } => {
            return name_reference(book, sheet.as_ref(), &name)
                .map(|(reference, _)| Data::Cells(reference));
        }
        Expr::Array(rows) => {
            if rows.len() > 1 && rows.iter().any(|row| row.len() != 1) {
                return Err(invalid());
            }
            let count = rows.iter().map(Vec::len).sum();
            (
                count,
                rows.into_iter()
                    .flatten()
                    .map(scalar)
                    .collect::<Result<Vec<_>, _>>()?,
            )
        }
        value => (1, vec![scalar(value)?]),
    };
    if count == 0 || count as u64 > MAX_RANGE_INSPECT_CELLS {
        return Err(invalid());
    }
    VbaArray::from_automation_values(vec![(1, count as i32)], points)
        .map(Data::Literal)
        .ok_or_else(invalid)
}

pub(super) struct Plot {
    pub kind: ChartType,
    pub order: usize,
    pub multi_level_axis: bool,
}

pub(super) fn write(
    book: &Presentation,
    owner: SlideId,
    formula: &str,
    local_name: &str,
    series: &mut Series,
    references: &mut SeriesCells,
    plot: Plot,
) -> Result<(), HostError> {
    let Plot {
        kind,
        order,
        multi_level_axis,
    } = plot;
    let Some(formula) = formula.strip_prefix('=') else {
        return Err(invalid());
    };
    let Ok(Expr::Call { name, args }) = parse(formula) else {
        return Err(invalid());
    };
    if name != "SERIES" && name != local_name {
        return Err(invalid());
    }
    let is_bubble = matches!(kind, ChartType::Bubble { .. });
    let mut args = args.into_iter();
    let title = args.next().ok_or_else(invalid)?;
    let categories = data(book, owner, args.next().ok_or_else(invalid)?)?;
    let values = data(book, owner, args.next().ok_or_else(invalid)?)?;
    let Some(Expr::Number(order_arg)) = args.next() else {
        return Err(invalid());
    };
    if order_arg != order as f64 {
        return Err(HostError::new(
            1004,
            "Series formula must use the current plot order",
        ));
    }
    let sizes = if is_bubble {
        data(book, owner, args.next().ok_or_else(invalid)?)?
    } else {
        Data::Missing
    };
    if args.next().is_some() {
        return Err(invalid());
    }
    match title {
        Expr::Text(name) => {
            references.name = None;
            series.name = name;
        }
        Expr::Missing => {
            references.name = None;
            series.name.clear();
        }
        Expr::Ref(area) if area.is_cell() => {
            let reference = data_reference(book, owner, &area)?;
            (series.name, _) = series_title_reference(book, &reference)?;
            references.name = Some(reference);
        }
        Expr::Name { sheet, name } => {
            let (reference, range) = name_reference(book, sheet.as_ref(), &name)?;
            if range_count(range) != 1 {
                return Err(invalid());
            }
            references.name = Some(reference);
        }
        _ => return Err(invalid()),
    }
    series.x_values.clear();
    series.categories.clear();
    series.literal_categories = None;
    references.categories = match categories {
        Data::Missing => None,
        Data::Cells(reference) => Some(reference),
        Data::Literal(array) => {
            if matches!(kind, ChartType::Scatter { .. } | ChartType::Bubble { .. }) {
                series.x_values = numeric_points(&array)?;
            } else if multi_level_axis {
                return Err(HostError::new(
                    445,
                    "Literal XValues cannot replace a multi-level category axis",
                ));
            } else {
                let (labels, literals) = literal_category_points(&array)?;
                series.categories = labels;
                series.literal_categories = Some(literals);
            }
            None
        }
    };
    series.values.clear();
    references.values = match values {
        Data::Missing => None,
        Data::Cells(reference) => Some(reference),
        Data::Literal(array) => {
            series.values = numeric_points(&array)?;
            None
        }
    };
    series.bubble_sizes.clear();
    references.sizes = match sizes {
        Data::Missing => None,
        Data::Cells(reference) => Some(reference),
        Data::Literal(array) => {
            series.bubble_sizes = numeric_points(&array)?;
            None
        }
    };
    Ok(())
}
