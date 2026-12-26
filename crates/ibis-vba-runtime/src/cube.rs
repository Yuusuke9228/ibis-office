// SPDX-License-Identifier: AGPL-3.0-only
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

//! Resolve cached OLAP coordinates without running a connection or MDX.
use crate::protocol::{CubeAxis, PivotSnapshot};
use ibis_vba::{HostError, Value};

fn invalid() -> HostError {
    HostError::new(1004, "The requested PivotTable data is not visible")
}

fn axis_index(
    axis: &CubeAxis,
    measure: usize,
    filters: &[(&str, &str)],
    used: &mut [bool],
) -> Option<u32> {
    let mut criteria = vec![None; axis.levels.len()];
    for (depth, level) in axis.levels.iter().enumerate() {
        let (hierarchy, leaf) = level.name.rsplit_once(".[").unwrap_or(("", &level.name));
        let caption = leaf.strip_suffix(']').unwrap_or(leaf);
        for (k, &(field, item)) in filters.iter().enumerate() {
            let by_hierarchy = !hierarchy.is_empty() && field.eq_ignore_ascii_case(hierarchy);
            if !by_hierarchy
                && !field.eq_ignore_ascii_case(&level.name)
                && !field.eq_ignore_ascii_case(caption)
            {
                continue;
            }
            if used[k] || criteria[depth].is_some() {
                return None;
            }
            let key = if let Some((prefix, key)) = item.rsplit_once(".&[") {
                if !prefix.eq_ignore_ascii_case(hierarchy)
                    && !prefix.eq_ignore_ascii_case(&level.name)
                {
                    return None;
                }
                key.strip_suffix(']')?.replace("]]", "]")
            } else if by_hierarchy {
                return None;
            } else {
                item.to_owned()
            };
            let mut matches = level
                .items
                .iter()
                .enumerate()
                .filter(|(_, v)| v.as_ref().is_some_and(|s| s.eq_ignore_ascii_case(&key)));
            criteria[depth] = Some(matches.next()?.0 as u32);
            if matches.next().is_some() {
                return None;
            }
            used[k] = true;
        }
    }
    if axis.levels.is_empty() && axis.lines.is_empty() {
        return Some(measure as u32);
    }
    let depth = criteria
        .iter()
        .rposition(Option::is_some)
        .map_or(0, |i| i + 1);
    let mut path = Vec::new();
    let mut found = None;
    for (i, (kind, repeat, items, data)) in axis.lines.iter().enumerate() {
        if *repeat as usize > path.len() {
            return None;
        }
        path.truncate(*repeat as usize);
        path.extend_from_slice(items);
        if *data as usize != measure {
            continue;
        }
        let matches = if axis.levels.is_empty() {
            kind.as_deref() != Some("blank")
        } else if depth == 0 {
            kind.as_deref() == Some("grand")
        } else if depth == axis.levels.len() {
            kind.is_none()
        } else {
            matches!(kind.as_deref(), Some("default" | "subtotal" | "sum")) && path.len() == depth
        };
        if !matches
            || criteria
                .iter()
                .enumerate()
                .any(|(j, n)| n.is_some() && path.get(j) != n.as_ref())
        {
            continue;
        }
        if found.replace(i as u32).is_some() {
            return None;
        }
    }
    found
}

pub(super) fn locate(pivot: &PivotSnapshot, args: &[Value]) -> Result<(u32, u32), HostError> {
    if args.len().is_multiple_of(2) || args.len() > 29 {
        return Err(HostError::new(
            450,
            "Expected a measure and field/item pairs",
        ));
    }
    let data = pivot.cube_data.as_ref().ok_or_else(invalid)?;
    let name = args[0].text();
    let m = data
        .measures
        .iter()
        .position(|s| s.eq_ignore_ascii_case(&name))
        .ok_or_else(invalid)?;
    let values = args[1..].iter().map(Value::text).collect::<Vec<_>>();
    let filters = values
        .as_chunks::<2>()
        .0
        .iter()
        .map(|p| (p[0].as_str(), p[1].as_str()))
        .collect::<Vec<_>>();
    let mut used = vec![false; filters.len()];
    let r = axis_index(
        &data.rows,
        if data.on_rows { m } else { 0 },
        &filters,
        &mut used,
    )
    .ok_or_else(invalid)?;
    let c = axis_index(
        &data.cols,
        if data.on_rows { 0 } else { m },
        &filters,
        &mut used,
    )
    .ok_or_else(invalid)?;
    let row = pivot
        .r1
        .checked_add(data.row_offset)
        .and_then(|n| n.checked_add(r))
        .ok_or_else(invalid)?;
    let col = pivot
        .c1
        .checked_add(data.col_offset)
        .and_then(|n| n.checked_add(c))
        .ok_or_else(invalid)?;
    if row > pivot.r2 || col > pivot.c2 || !used.iter().all(|v| *v) {
        return Err(invalid());
    }
    Ok((row, col))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::protocol::CubeLevel;

    fn rows() -> CubeAxis {
        CubeAxis {
            levels: vec![
                CubeLevel {
                    name: "[Sales].[Region].[Region]".into(),
                    items: vec![Some("East".into()), Some("West".into())],
                },
                CubeLevel {
                    name: "[Sales].[Store].[Store]".into(),
                    items: vec![Some("A]1".into()), Some("B".into())],
                },
            ],
            lines: vec![
                (None, 0, vec![0, 0], 0),
                (None, 2, vec![], 1),
                (None, 1, vec![1], 0),
                (Some("default".into()), 0, vec![0], 0),
                (None, 0, vec![1, 1], 0),
                (Some("grand".into()), 0, vec![], 0),
            ],
        }
    }

    #[test]
    fn compressed_coordinates_distinguish_measures_and_subtotals() {
        let axis = rows();
        let filter = [
            ("Region", "East"),
            ("[Sales].[Store]", "[Sales].[Store].&[A]]1]"),
        ];
        let mut used = [false; 2];
        assert_eq!(axis_index(&axis, 1, &filter, &mut used), Some(1));
        assert_eq!(used, [true, true]);
        assert_eq!(
            axis_index(
                &axis,
                0,
                &[("Region", "East"), ("Store", "B")],
                &mut [false; 2]
            ),
            Some(2)
        );
        assert_eq!(axis_index(&axis, 0, &filter[..1], &mut [false]), Some(3));
        assert_eq!(axis_index(&axis, 0, &[], &mut []), Some(5));
    }

    #[test]
    fn reject_ambiguous_malformed_or_wrong_hierarchy() {
        let mut axis = rows();
        for filter in [
            [("Store", "B")],
            [("Region", "[Sales].[Store].&[East]")],
            [("Region", "Unknown")],
        ] {
            assert_eq!(axis_index(&axis, 0, &filter, &mut [false]), None);
        }
        assert_eq!(
            axis_index(
                &axis,
                0,
                &[("Region", "East"), ("Region", "West")],
                &mut [false; 2]
            ),
            None
        );
        axis.lines[0].1 = 1;
        assert_eq!(axis_index(&axis, 0, &[], &mut []), None);
    }
}
