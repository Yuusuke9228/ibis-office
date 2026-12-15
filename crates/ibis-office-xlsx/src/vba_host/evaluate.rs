// SPDX-License-Identifier: AGPL-3.0-only

use ibis_calc::{
    eval::{Ctx, Stored, Value as CalcValue},
    formula::{BinaryOp, Expr, parse},
};
use ibis_doc_model::{CellError, CellValue, SlideId, sheet_calc::BookView};
use ibis_vba::{HostError, Value};

use super::{
    MAX_RANGE_AREAS, MAX_RANGE_INSPECT_CELLS, RangeView, WorksheetHost, corners,
    worksheet_functions::{array_result, cell_result},
};

pub(super) fn evaluate_expression(arguments: &[Value]) -> Result<Option<Expr>, HostError> {
    let source = match arguments {
        [Value::Text(text)] => text,
        [] | [Value::Missing] => {
            return Err(HostError::new(449, "Evaluate requires Name"));
        }
        [Value::Null] => return Err(HostError::new(94, "Invalid use of Null")),
        [_] => {
            return Err(HostError::new(
                13,
                "Evaluate requires a name or formula string",
            ));
        }
        _ => return Err(HostError::new(450, "Evaluate requires one argument")),
    };
    if source.encode_utf16().count() > 255 {
        return Err(HostError::new(
            1004,
            "Evaluate accepts at most 255 characters",
        ));
    }
    let source = source.trim();
    let source = source.strip_prefix('=').unwrap_or(source);
    Ok(parse(source)
        .or_else(|_| parse(&format!("({source})")))
        .ok())
}

pub(super) fn evaluate_error(error: CellError) -> Result<Option<Value>, HostError> {
    cell_result(CellValue::Error(error), "Evaluate", false).map(Some)
}

pub(super) fn evaluate_scalar(value: CalcValue) -> Result<Option<Value>, HostError> {
    match value {
        CalcValue::Array(array) => {
            if array.data.len() > MAX_RANGE_INSPECT_CELLS as usize {
                return Err(HostError::new(
                    28,
                    "Evaluate result exceeds the array element limit",
                ));
            }
            array_result(&array, "Evaluate").map(Some)
        }
        value => cell_result(value.to_cell(), "Evaluate", false).map(Some),
    }
}

// Check the tree before emitting any VBA calls. A long chain of binary
// operators can be deep even when the formula has no nested parentheses.
fn check_project_depth(root: &Expr) -> Result<(), HostError> {
    let mut pending = vec![(root, 0)];
    while let Some((expr, depth)) = pending.pop() {
        if depth > 128 {
            return Err(HostError::new(28, "Project formula exceeds the expression stack limit"));
        }
        match expr {
            Expr::Call { args, .. } => pending.extend(args.iter().map(|arg| (arg, depth + 1))),
            Expr::Neg(child) | Expr::Plus(child) | Expr::Percent(child) => pending.push((child, depth + 1)),
            Expr::Binary(_, left, right) => {
                pending.push((left, depth + 1));
                pending.push((right, depth + 1));
            }
            _ => {}
        }
    }
    Ok(())
}

// A selector may be evaluated again by the calculation engine if the chosen
// branch has no project function. Do not probe volatile calls, arrays or names.
fn stable_selector(expr: &Expr) -> bool {
    match expr {
        Expr::Bool(_) | Expr::Number(_) | Expr::Text(_) | Expr::Error(_) => true,
        Expr::Ref(area) => area.is_cell(),
        Expr::Neg(arg) | Expr::Plus(arg) | Expr::Percent(arg) => stable_selector(arg),
        Expr::Binary(_, left, right) => stable_selector(left) && stable_selector(right),
        _ => false,
    }
}

// Only functions with eager value arguments may consume already computed
// VBA results. In particular, never walk both arms of IF or CHOOSE here.
fn eager_function(name: &str, count: usize) -> Option<&'static str> {
    if !matches!(name, "SUM" | "AVERAGE" | "MIN" | "MAX" | "PRODUCT" | "ABS" | "INT"
        | "ROUND" | "ROUNDUP" | "ROUNDDOWN" | "MOD" | "POWER" | "SQRT"
        | "LEN" | "LEFT" | "RIGHT" | "MID" | "LOWER" | "UPPER" | "TRIM"
        | "COUNT" | "COUNTA" | "MEDIAN" | "LARGE" | "SMALL" | "SUMPRODUCT"
        | "STDEV" | "STDEVP" | "STDEV.S" | "STDEV.P" | "VAR" | "VARP" | "VAR.S" | "VAR.P"
        | "MROUND" | "QUOTIENT" | "SIGN" | "TRUNC" | "EXP" | "LN" | "LOG" | "LOG10"
        | "INDEX" | "MATCH" | "XMATCH" | "LOOKUP" | "VLOOKUP" | "HLOOKUP"
        | "COUNTIF" | "SUMIF" | "AVERAGEIF" | "COUNTIFS" | "SUMIFS" | "AVERAGEIFS"
        | "FIND" | "SEARCH" | "SUBSTITUTE" | "REPLACE" | "CLEAN" | "PROPER" | "REPT"
        | "UNICHAR" | "UNICODE" | "EXACT" | "CONCATENATE" | "CONCAT" | "TEXTJOIN"
        | "ISERROR" | "ISERR" | "ISNA" | "ISNUMBER" | "ISTEXT" | "ISLOGICAL" | "NOT") {
        return None;
    }
    let info = ibis_calc::functions::table::function_info(name)?;
    (usize::from(info.min_args)..=usize::from(info.max_args)).contains(&count).then_some(info.name)
}

fn conditional_operator(name: &str, count: usize) -> bool {
    match name {
        "IF" => matches!(count, 2 | 3),
        "CHOOSE" => (2..=255).contains(&count),
        "IFERROR" | "IFNA" => count == 2,
        _ => false,
    }
}

const BINARY: &[(BinaryOp, &str)] = &[
    (BinaryOp::Add, "+"), (BinaryOp::Sub, "-"), (BinaryOp::Mul, "*"),
    (BinaryOp::Div, "/"), (BinaryOp::Pow, "^"), (BinaryOp::Concat, "&"),
    (BinaryOp::Eq, "="), (BinaryOp::Ne, "<>"), (BinaryOp::Gt, ">"),
    (BinaryOp::Ge, ">="), (BinaryOp::Lt, "<"), (BinaryOp::Le, "<="),
];

// Work from parsed calls, never from quoted text that merely looks like a
// function. Only descend into expressions supported by the project planner.
fn contains_project_call(formula: &str, names: &std::collections::BTreeSet<String>) -> bool {
    if !formula.contains('(') { return false }
    let Ok(root) = parse(formula) else { return false };
    let mut pending = vec![&root];
    while let Some(expr) = pending.pop() {
        match expr {
            Expr::Call { name, args } => {
                if names.contains(&name.to_lowercase()) {
                    return true;
                }
                if conditional_operator(name, args.len()) || eager_function(name, args.len()).is_some() {
                    pending.extend(args);
                }
            }
            Expr::Neg(child) | Expr::Plus(child) | Expr::Percent(child) => {
                pending.push(child);
            }
            Expr::Binary(_, left, right) => {
                pending.push(left);
                pending.push(right);
            }
            _ => {}
        }
    }
    false
}

// A legacy CSE range broadcasts singleton axes. Uncovered cells of
// a larger destination receive #N/A, just like native fixed arrays.
fn fixed_formula_item(value: &Value, row: u32, column: u32) -> Result<Value, HostError> {
    let Value::Array(array) = value else { return Ok(value.clone()) };
    let index = |(low, high): (i32, i32), delta: u32| {
        if low == high { Some(low) } else { low.checked_add(delta as i32) }
    };
    let item = match *array.bounds() {
        [x] => index(x, column).and_then(|col| array.value_at(&[col])),
        [y, x] => index(y, row).zip(index(x, column))
            .and_then(|(r, c)| array.value_at(&[r, c])),
        _ => return Err(HostError::new(1004, "Expected a one- or two-dimensional formula result")),
    };
    Ok(item.unwrap_or(Value::Error(2042)))
}

type FormulaRequests = Vec<(super::ObjectHandle, String)>;

#[derive(Default)]
struct Pass {
    level: usize,
    cyclic: bool,
    // Native members keyed by the number of project calls preceding them
    // in the selected range's row-major iteration order.
    peers: std::collections::BTreeMap<usize, Vec<(SlideId, u32, u32)>>,
    requests: FormulaRequests,
    cells: Vec<(SlideId, u32, u32)>,
}

struct Iteration {
    pass: Pass,
    index: usize,
    remaining: u32,
    tolerance: f64,
    max_delta: f64,
    protected: Vec<(SlideId, u32, u32)>,
}

impl Iteration {
    fn delta(old: Option<f64>, new: Option<f64>) -> f64 {
        match (old, new) {
            (Some(a), Some(b)) => (a - b).abs(),
            (None, None) => 0.0,
            _ => f64::INFINITY,
        }
    }
}

pub(super) struct Calculation {
    receiver: super::ObjectHandle,
    spill_functions: Vec<String>,
    published: Vec<(SlideId, u32, u32)>,
    finished_cycles: std::collections::BTreeSet<(SlideId, u32, u32)>,
    previous: std::collections::BTreeMap<(SlideId, u32, u32), ibis_doc_model::CellRange>,
    iteration: Option<Iteration>,
    pub(super) current: usize,
    volatility: std::collections::BTreeMap<(SlideId, u32, u32), bool>,
    remaining: std::collections::VecDeque<Pass>,
    native: std::collections::VecDeque<(usize, u32, u32)>,
    row_major: bool,
    refresh_dependents: bool,
    cells: Vec<(SlideId, u32, u32)>,
}

impl WorksheetHost<'_> {
    pub(super) fn application_volatile(&mut self, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        if arguments.len() > 1 {
            return Err(HostError::new(450, "Volatile takes at most one argument"));
        }
        if let Some(plan) = self.calculating_project.as_mut() {
            let &cell = plan.cells.get(plan.current)
                .ok_or_else(|| HostError::new(1004, "Missing worksheet caller"))?;
            let enabled = super::address_flag(arguments.first(), true)
                .map_err(|err| HostError::new(err.number, "Expected a Boolean Volatile argument"))?;
            plan.volatility.insert(cell, enabled);
        }
        Ok(Some(Value::Empty))
    }

    pub(super) fn application_caller(&mut self, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        if !matches!(arguments, [] | [Value::Missing]) {
            return Err(HostError::new(450, "Caller index requires an array caller"));
        }
        if let Some(plan) = &self.calculating_project {
            let &(sheet, row, col) = plan.cells.get(plan.current)
                .ok_or_else(|| HostError::new(1004, "Missing worksheet caller"))?;
            let area = self.sheet(sheet)?.legacy_array_regions.get(&(row, col)).copied()
                .unwrap_or_else(|| corners(row, col, row, col));
            return self.register_range(sheet, std::sync::Arc::from([area]), RangeView::Cells);
        }
        if self.auto_macro_context {
            return Ok(Some(Value::Text(self.book_name.clone())));
        }
        Ok(Some(Value::Error(2023)))
    }

    // Only a running project can request calculation. Never discover or
    // invoke VBA while opening a file, rendering cells or restoring Undo.
    pub(super) fn begin_calculated_cells(
        &mut self, receiver: Option<super::ObjectHandle>, functions: &[&str], row_major: bool,
    ) -> Result<Vec<(super::ObjectHandle, String)>, HostError> {
        self.schedule_project_cells(receiver, functions, row_major, None, Default::default())
    }

    fn schedule_project_cells(
        &mut self, receiver: Option<super::ObjectHandle>, functions: &[&str], row_major: bool,
        spill: Option<Vec<(SlideId, u32, u32)>>,
        finished_cycles: std::collections::BTreeSet<(SlideId, u32, u32)>,
    ) -> Result<FormulaRequests, HostError> {
        let following_spill = spill.is_some();
        let mut preceding = std::mem::take(&mut self.preceding_spills);
        let dirty = if receiver.is_none() || following_spill {
            let edits = spill.unwrap_or_else(|| std::mem::take(&mut self.project_edits));
            if functions.is_empty() || edits.is_empty() {
                return Ok(Vec::new());
            }
            let document = self.staged.presentation();
            let view = BookView::new(document);
            let mut edits = edits;
            self.ranges.volatile_formulas.retain(|&(sheet, row, column), formula| {
                let current = ibis_doc_model::sheet_calc::worksheet_by_id(document, sheet)
                    .and_then(|data| data.cell(row, column))
                    .and_then(|cell| cell.formula.as_deref());
                if current != Some(formula.as_str()) { return false }
                if !following_spill { edits.push((sheet, row, column)); }
                true
            });
            let changed = edits.into_iter().filter_map(|(sheet, row, col)| {
                Some((view.index_of_slide(sheet)?, row, col))
            }).collect::<Vec<_>>();
            // A project formula may read only a child of another array.
            // Follow those dependencies transitively, once per dirty anchor.
            let mut affected = if following_spill { view.spill_dependents(&changed) } else { view.dirty_formula_cells(&changed) };
            let mut pending = affected.iter().copied().collect::<Vec<_>>();
            let mut budget = super::MAX_CELL_WRITES;
            while !pending.is_empty() {
                let mut extra = Vec::new();
                for (tab, row, col) in pending.drain(..) {
                    let Some(sheet) = view.worksheet_id(tab) else { continue };
                    let Some(data) = ibis_doc_model::sheet_calc::worksheet_by_id(document, sheet) else { continue };
                    let Some(area) = preceding.get(&(sheet, row, col))
                        .or_else(|| data.legacy_array_regions.get(&(row, col)))
                        .or_else(|| data.spills.get(&(row,col)).filter(|&&area| super::active_spill(data, (row,col), area)))
                    else { continue };
                    if super::range_count(*area) <= 1 { continue; }
                    for (r, c) in super::range_cells(&[*area]) {
                        if (r, c) == (row, col) { continue; }
                        budget = budget.checked_sub(1).ok_or_else(|| HostError::new(7, "Project array dependency limit exceeded"))?;
                        extra.push((tab, r, c));
                    }
                }
                if extra.is_empty() { break; }
                for cell in view.spill_dependents(&extra) {
                    if affected.insert(cell) { pending.push(cell); }
                }
            }
            if affected.is_empty() { return Ok(Vec::new()) }
            Some(affected.into_iter().filter_map(|(index, row, col)| {
                let cell = (view.worksheet_id(index)?, row, col);
                (!finished_cycles.contains(&cell)).then_some(cell)
            }).collect::<std::collections::BTreeSet<_>>())
        } else {
            None
        };
        let receiver = receiver.unwrap_or(super::APPLICATION_OBJECT);
        let (sheets, areas) = if receiver == super::APPLICATION_OBJECT {
            (ibis_doc_model::sheet_calc::worksheet_tabs(self.staged.presentation())
                .filter_map(|(id, _)| id).collect::<Vec<_>>(), None)
        } else if let Some(sheet) = self.bound_worksheet(receiver) {
            (vec![sheet], None)
        } else if let Ok(range) = self.range(receiver) {
            (vec![range.worksheet], Some(range.areas))
        } else {
            return Ok(Vec::new());
        };
        let names: std::collections::BTreeSet<_> = functions.iter().map(|s| s.to_lowercase()).collect();
        let mut tasks = Vec::new();
        let mut cells = Vec::new();
        let refresh_dependents = !row_major && (receiver == super::APPLICATION_OBJECT
            || !self.staged.presentation().workbook.as_ref().is_some_and(|book| book.calc_mode == super::CalcMode::Manual));
        let mut native = Vec::new();
        let mut checks = 0_u64;
        for sheet in sheets {
            let handle = self.worksheet_object(sheet);
            let data = self.sheet(sheet)?;
            // Dirty coordinates are already indexed. Do not scan a whole
            // worksheet for each individual VBA write in automatic mode.
            let candidates: Box<dyn Iterator<Item = &super::SheetCell> + '_> = match &dirty {
                Some(dirty) => Box::new(
                    dirty.range((sheet, 0, 0)..=(sheet, u32::MAX, u32::MAX))
                        .filter_map(|&(_, row, column)| data.cell(row, column)),
                ),
                None => Box::new(data.cells.iter()),
            };
            for cell in candidates {
                let Some(formula) = cell.formula.as_deref() else { continue };
                let (row, column) = (cell.row, cell.column);
                checks += areas.as_ref().map_or(0, |ranges| ranges.len() as u64);
                if checks > MAX_RANGE_INSPECT_CELLS {
                    return Err(HostError::new(7, "Project formula inspection limit exceeded"));
                }
                if areas.as_ref().is_some_and(|ranges| !ranges.iter().any(|area| area.contains_cell(row, column))) {
                    continue;
                }
                if !contains_project_call(formula, &names) {
                    if !refresh_dependents { native.push((row, column)); }
                    continue;
                }
                if tasks.len() >= super::MAX_CELL_WRITES - self.writes {
                    return Err(HostError::new(7, "Project formula calculation limit exceeded"));
                }
                tasks.push((handle, formula.to_owned()));
                cells.push((sheet, row, column));
            }
        }
        if !cells.is_empty() {
            let view = BookView::new(self.staged.presentation());
            let mut coords = cells.iter().map(|&(sheet, row, col)| {
                view.index_of_slide(sheet).map(|index| (index, row, col))
                    .ok_or_else(|| HostError::new(1004, "Missing project calculation worksheet"))
            }).collect::<Result<Vec<_>, _>>()?;
            let project_count = coords.len();
            let mut children = Vec::new();
            if !row_major {
                for (&cell, &anchor) in cells.iter().zip(&coords) {
                    let area = preceding.get(&cell).copied().unwrap_or(self.iteration_area(cell)?);
                    if super::range_count(area) > 1 { preceding.insert(cell, area); }
                    if super::range_count(area) == 1 { continue; }
                    for (row, col) in super::range_cells(&[area]) {
                        let child = (anchor.0, row, col);
                        if child == anchor { continue; }
                        if children.len() >= super::MAX_CELL_WRITES {
                            return Err(HostError::new(7, "Project array dependency limit exceeded"));
                        }
                        children.push((child, anchor));
                    }
                }
            }
            if !native.is_empty() {
                let index = coords[0].0;
                if !row_major && !following_spill {
                    // The initial manual pass has already evaluated independent
                    // native formulas. Only repeat selected dependents of VBA.
                    let mut inputs = coords.clone();
                    inputs.extend(children.iter().map(|&(child, _)| child));
                    let affected = view.dirty_formula_cells(&inputs);
                    native.retain(|&(row, col)| affected.contains(&(index, row, col)));
                }
                coords.extend(native.iter().map(|&(row, col)| (index, row, col)));
            }
            let mut peers = Vec::new();
            let levels = if row_major {
                let mut order: Vec<_> = (0..coords.len()).collect();
                order.sort_unstable_by_key(|&index| coords[index]);
                let mut ranks = vec![0; order.len()];
                for (rank, index) in order.into_iter().enumerate() {
                    ranks[index] = rank;
                }
                ranks.into_iter().map(|rank| (rank, None)).collect()
            } else {
                let schedule = view.external_array_schedule(&coords, refresh_dependents, &children, |cell, level, id| {
                    if peers.len() <= super::MAX_CELL_WRITES {
                        peers.push((cell, level, id));
                    }
                });
                if peers.len() > super::MAX_CELL_WRITES {
                    return Err(HostError::new(7, "Native iteration peer limit exceeded"));
                }
                schedule
                    .ok_or_else(|| HostError::new(1004, "Incomplete project calculation graph"))?
            };
            if levels.iter().any(|(_, cycle)| cycle.is_some()) {
                if !self.staged.presentation().workbook.as_ref().is_some_and(|book| book.iterate) {
                    return Err(HostError::new(1004, "Circular project calculation requires iteration"));
                }
            }
            let native_levels = &levels[project_count..];
            let mut groups = std::collections::BTreeMap::new();
            for ((cell, request), (level, cycle)) in cells.into_iter().zip(tasks).zip(levels.iter().copied()) {
                let group = groups.entry((level, cycle)).or_insert_with(Pass::default);
                group.level = level;
                group.cyclic = cycle.is_some();
                group.cells.push(cell);
                group.requests.push(request);
            }
            peers.sort_unstable();
            for ((tab, row, col), level, id) in peers {
                let sheet = view.worksheet_id(tab)
                    .ok_or_else(|| HostError::new(1004, "Missing iteration worksheet"))?;
                let group = groups.get_mut(&(level, Some(id)))
                    .ok_or_else(|| HostError::new(1004, "Missing iteration component"))?;
                let slot = group.cells.partition_point(|&(sheet, r, c)| {
                    (view.index_of_slide(sheet), r, c) < (Some(tab), row, col)
                });
                group.peers.entry(slot).or_default().push((sheet, row, col));
            }
            let mut pending = Vec::new();
            for ((row, col), &(level, cycle)) in native.into_iter().zip(native_levels) {
                if let Some(group) = cycle.and_then(|id| groups.get_mut(&(level, Some(id)))) {
                    let slot = group.cells.partition_point(|&(_, r, c)| (r, c) < (row, col));
                    group.peers.entry(slot).or_default().push((group.cells[0].0, row, col));
                } else {
                    pending.push((level, row, col));
                }
            }
            let mut remaining: std::collections::VecDeque<_> = groups.into_values().collect();
            let first = remaining.pop_front().expect("nonempty project calculation");
            pending.sort_unstable();
            let calculation = Calculation {
                receiver,
                spill_functions: if row_major { Vec::new() } else { names.into_iter().collect() },
                published: Vec::new(), finished_cycles,
                previous: preceding,
                current: 0, volatility: Default::default(), cells: Vec::new(), remaining,
                refresh_dependents, row_major, native: pending.into(), iteration: None,
            };
            tasks = self.start_project_pass(calculation, first)?;
        } else if following_spill && !native.is_empty() {
            // Scoped Calculate in manual mode leaves outside formulas alone.
            // All candidates here were already filtered by sheet and range.
            let sheet = self.bound_worksheet(receiver)
                .or_else(|| self.range(receiver).ok().map(|range| range.worksheet))
                .ok_or_else(|| HostError::new(1004, "Missing spill calculation worksheet"))?;
            self.execute_recalculating(super::SheetCommand::CalculateRange {
                sheet, ranges: ibis_doc_model::sheet::ranges_from_cells(native), row_major: false,
            })?;
        }
        Ok(tasks)
    }

    // Leave later formula caches untouched until their turn, even when
    // a project function reads forward through a cell reference.
    fn calculate_native_prefix(&mut self, plan: &mut Calculation, before: Option<usize>) -> Result<(), HostError> {
        let sheet = plan.cells[0].0;
        let mut cells = Vec::new();
        while let Some(&(level, row, column)) = plan.native.front()
            && before.is_none_or(|limit| level < limit)
        {
            plan.native.pop_front();
            cells.push((row, column));
        }
        if !cells.is_empty() {
            self.execute_recalculating(super::SheetCommand::CalculateRange {
                sheet, ranges: ibis_doc_model::sheet::ranges_from_cells(cells), row_major: plan.row_major,
            })?;
        }
        Ok(())
    }

    fn start_project_pass(&mut self, mut plan: Calculation, pass: Pass) -> Result<FormulaRequests, HostError> {
        plan.current = 0;
        plan.cells = pass.cells.clone();
        self.calculate_native_prefix(&mut plan, Some(pass.level))?;
        let requests = if pass.cyclic {
            let book = self.staged.presentation().workbook.as_ref()
                .ok_or_else(|| HostError::new(1004, "Missing iteration settings"))?;
            let remaining = book.max_iterations.max(1);
            let tolerance = book.max_change.0;
            // The native evaluator starts a cycle from numeric caches, or
            // zero if a formula has no previous numeric value.
            let mut seeds = Vec::new();
            let mut values = Vec::new();
            let mut budget = super::MAX_CELL_WRITES - self.writes;
            for &key @ (sheet, row, col) in pass.cells.iter().chain(pass.peers.values().flatten()) {
                let data = self.sheet(sheet)?;
                let area = self.iteration_area(key)?;
                let count = super::range_count(area) as usize;
                budget = budget.checked_sub(count)
                    .ok_or_else(|| HostError::new(7, "Iteration seed limit exceeded"))?;
                let mut seed = Vec::with_capacity(count);
                let mut needed = false;
                for (r, c) in super::range_cells(&[area]) {
                    let number = if let Some(CellValue::Number(n)) = data.cell(r, c).map(|cell| &cell.value) {
                        *n
                    } else {
                        needed = true;
                        self.iteration_seeds.get(&(sheet, r, c))
                            .filter(|(formula, _)| data.cell(row, col).and_then(|cell| cell.formula.as_deref()) == Some(formula.as_str()))
                            .map_or(0.0, |(_, value)| *value)
                    };
                    seed.push(Value::Double(number));
                }
                if needed {
                    seeds.push(key);
                    values.push(Some(if count == 1 {
                        seed.pop().expect("one seed")
                    } else {
                        let rows = (area.last_row - area.first_row + 1) as i32;
                        let cols = (area.last_column - area.first_column + 1) as i32;
                        Value::Array(Box::new(super::VbaArray::matrix(rows, cols, seed)
                            .ok_or_else(|| HostError::new(7, "Invalid iteration seed dimensions"))?))
                    }));
                }
            }
            if !seeds.is_empty() {
                self.apply_calculation_pass(&seeds, false, values, &[])?;
            }
            plan.cells.truncate(1);
            let requests = vec![pass.requests[0].clone()];
            // A dependent refresh must not re-enter any member of this
            // component until its own turn, including native intermediates.
            let protected = if plan.refresh_dependents {
                pass.cells.iter().chain(pass.peers.values().flatten()).copied().collect()
            } else {
                Vec::new()
            };
            let mut cycle = Iteration { pass, index: 0, remaining, tolerance, max_delta: 0.0, protected };
            self.calculate_iteration_peers(&mut cycle)?;
            plan.iteration = Some(cycle);
            requests
        } else {
            pass.requests
        };
        self.calculating_project = Some(plan);
        Ok(requests)
    }

    fn calculate_iteration_peers(&mut self, cycle: &mut Iteration) -> Result<(), HostError> {
        let Some(peers) = cycle.pass.peers.get(&cycle.index) else { return Ok(()) };
        for &cell @ (sheet, row, column) in peers {
            let view = BookView::new(self.staged.presentation());
            let index = view.index_of_slide(sheet)
                .ok_or_else(|| HostError::new(1004, "Missing iteration worksheet"))?;
            // Read published peer caches, never recursively evaluate the
            // project call or a cell outside the selected range.
            let result = view.calculate_only(&[(index, row, column)]).pop()
                .filter(|r| !r.unsupported && r.image.is_none())
                .ok_or_else(|| HostError::new(1004, "Unsupported native iteration formula"))?;
            let value = if let Some((rows, columns, items)) = result.spill {
                if rows == 0 || columns == 0 || rows.checked_mul(columns) != Some(items.len())
                    || items.len() > super::MAX_CELL_WRITES - self.writes
                {
                    return Err(HostError::new(7, "Native iteration array exceeds the VBA cell limit"));
                }
                let items = items.into_iter().map(|item| cell_result(item, "Calculate", false))
                    .collect::<Result<Vec<_>, _>>()?;
                Value::Array(Box::new(super::VbaArray::matrix(rows as i32, columns as i32, items)
                    .ok_or_else(|| HostError::new(1004, "Invalid native iteration dimensions"))?))
            } else {
                cell_result(result.value, "Calculate", false)?
            };
            let delta = self.publish_iteration(cell, value, &cycle.protected)?;
            cycle.max_delta = cycle.max_delta.max(delta);
        }
        Ok(())
    }

    // A stable anchor alone is insufficient for both native and VBA arrays.
    // Publish every element before the next member of the cycle reads it.
    fn publish_iteration(&mut self, cell: (SlideId, u32, u32), value: Value, protected: &[(SlideId, u32, u32)]) -> Result<f64, HostError> {
        let area = self.iteration_area(cell)?;
        let previous = super::range_cells(&[area])
            .map(|(r, c)| self.iteration_number((cell.0, r, c)))
            .collect::<Result<Vec<_>, _>>()?;
        self.apply_calculation_pass(&[cell], !protected.is_empty(), vec![Some(value)], protected)?;
        if self.iteration_area(cell)? != area {
            return Ok(f64::INFINITY);
        }
        let mut delta = 0.0_f64;
        for ((r, c), old) in super::range_cells(&[area]).zip(previous) {
            let new = self.iteration_number((cell.0, r, c))?;
            delta = delta.max(Iteration::delta(old, new));
        }
        Ok(delta)
    }

    fn iteration_area(&self, (sheet, row, col): (SlideId, u32, u32)) -> Result<ibis_doc_model::CellRange, HostError> {
        let data = self.sheet(sheet)?;
        let anchor = (row, col);
        let area = data.legacy_array_regions.get(&anchor).copied()
            .or_else(|| data.spills.get(&anchor).copied().filter(|&area| super::active_spill(data, anchor, area)))
            .unwrap_or_else(|| corners(row, col, row, col));
        if super::range_count(area) > super::MAX_CELL_WRITES as u64 {
            return Err(HostError::new(7, "Iteration output limit exceeded"));
        }
        Ok(area)
    }

    fn iteration_number(&self, (sheet, row, column): (SlideId, u32, u32)) -> Result<Option<f64>, HostError> {
        Ok(match self.sheet(sheet)?.cell(row, column).map(|cell| &cell.value) {
            Some(CellValue::Number(n)) => Some(*n),
            _ => None,
        })
    }

    pub(super) fn commit_calculated_cells(&mut self, results: Vec<Option<Value>>) -> Result<FormulaRequests, HostError> {
        let Some(mut calculation) = self.calculating_project.take() else {
            return Err(HostError::new(1004, "No project calculation in progress"));
        };
        if results.is_empty() { return Ok(Vec::new()) }
        if results.len() != calculation.cells.len() {
            return Err(HostError::new(1004, "Incomplete project calculation"));
        }
        if let Some(mut cycle) = calculation.iteration.take() {
            let value = results.into_iter().next().flatten()
                .ok_or_else(|| HostError::new(1004, "Missing iterative formula result"))?;
            let delta = self.publish_iteration(calculation.cells[0], value, &cycle.protected)?;
            cycle.max_delta = cycle.max_delta.max(delta);
            cycle.index += 1;
            self.calculate_iteration_peers(&mut cycle)?;
            if cycle.index == cycle.pass.cells.len() {
                cycle.remaining -= 1;
                if cycle.remaining > 0 && cycle.max_delta > cycle.tolerance {
                    cycle.index = 0;
                    cycle.max_delta = 0.0;
                    self.calculate_iteration_peers(&mut cycle)?;
                }
            }
            if cycle.index < cycle.pass.cells.len() {
                calculation.current = 0;
                calculation.cells[0] = cycle.pass.cells[cycle.index];
                let request = cycle.pass.requests[cycle.index].clone();
                calculation.iteration = Some(cycle);
                self.calculating_project = Some(calculation);
                return Ok(vec![request]);
            }
            // While running, cells only holds the current VBA request. After
            // convergence inspect every producer, including native peers, for
            // spill children absent from the graph at the start of this pass.
            calculation.cells = cycle.pass.cells;
            for peer in cycle.pass.peers.into_values().flatten() {
                // Native peers aren't external graph inputs. Their children
                // did not participate in ordering even for an unchanged shape.
                calculation.previous.remove(&peer);
                calculation.cells.push(peer);
            }
            // A reader inside this component already saw the peer caches
            // during iteration. Rediscovery must not reset MaxIterations.
            calculation.finished_cycles.extend(calculation.cells.iter().copied());
            if calculation.finished_cycles.len() > super::MAX_CELL_WRITES {
                return Err(HostError::new(7, "Iteration component limit exceeded"));
            }
        } else {
            self.apply_calculation_pass(&calculation.cells, calculation.refresh_dependents, results, &[])?;
        }
        // Previously empty children cannot be in the original dependency
        // graph. Only schedule their readers, without replaying volatile roots.
        if !calculation.spill_functions.is_empty() {
            for &cell @ (sheet, row, col) in &calculation.cells {
                let data = self.sheet(sheet)?;
                let Some(&area) = data.spills.get(&(row, col)) else { continue };
                if !super::active_spill(data, (row, col), area) { continue; }
                let old = calculation.previous.get(&cell);
                if old == Some(&area) { continue; }
                for (r, c) in super::range_cells(&[area]) {
                    if (r, c) == (row, col) || old.is_some_and(|a| a.contains_cell(r, c)) { continue; }
                    if calculation.published.len() >= super::MAX_CELL_WRITES {
                        return Err(HostError::new(7, "Project spill dependency limit exceeded"));
                    }
                    calculation.published.push((sheet, r, c));
                }
            }
        }
        if let Some(next) = calculation.remaining.pop_front() {
            return self.start_project_pass(calculation, next);
        }
        self.calculate_native_prefix(&mut calculation, None)?;
        // Only publish volatility after every pass succeeded. A replacement
        // formula at the same address must not inherit the previous flag.
        if !calculation.volatility.is_empty() {
            let mut updates = Vec::new();
            let mut count = self.ranges.volatile_formulas.len();
            let mut bytes: usize = self.ranges.volatile_formulas.values().map(String::len).sum();
            for (cell @ (sheet, row, col), enabled) in calculation.volatility {
                if let Some(previous) = self.ranges.volatile_formulas.get(&cell) {
                    count -= 1;
                    bytes -= previous.len();
                }
                let formula = if enabled {
                    let text = self.sheet(sheet)?.cell(row, col).and_then(|cell| cell.formula.as_deref())
                        .ok_or_else(|| HostError::new(1004, "Missing volatile formula"))?;
                    count += 1;
                    bytes += text.len();
                    Some(text.to_owned())
                } else {
                    None
                };
                updates.push((cell, formula));
            }
            if count > super::MAX_CELL_WRITES || bytes > super::MAX_CELL_TEXT_BYTES {
                return Err(HostError::new(7, "Volatile formula budget exceeded"));
            }
            for (cell, formula) in updates {
                if let Some(text) = formula {
                    self.ranges.volatile_formulas.insert(cell, text);
                } else {
                    self.ranges.volatile_formulas.remove(&cell);
                }
            }
        }
        if !calculation.published.is_empty() {
            let names = calculation.spill_functions.iter().map(String::as_str).collect::<Vec<_>>();
            return self.schedule_project_cells(Some(calculation.receiver), &names, false, Some(calculation.published), calculation.finished_cycles);
        }
        Ok(Vec::new())
    }

    fn apply_calculation_pass(
        &mut self, cells: &[(SlideId, u32, u32)], refresh_dependents: bool, results: Vec<Option<Value>>,
        external_inputs: &[(SlideId, u32, u32)],
    ) -> Result<(), HostError> {
        use ibis_doc_model::{
            CellInput, Command, SheetCommand, sheet::CellKind,
            sheet_command::{CellSlot, SheetPatch, display_text},
        };
        let date1904 = self.staged.presentation().workbook.as_ref().is_some_and(|book| book.date1904);
        let mut patches = Vec::<SheetPatch>::new();
        let mut spills = Vec::new();
        let mut spill_inputs = Vec::new();
        let mut spill_anchors = Vec::new();
        let mut calculated = Vec::new();
        let mut bytes = self.text_bytes;
        let mut cache_value = |item, row, column| -> Result<CellValue, HostError> {
            let value = match super::cell_input(item, "value2", date1904, (row, column))? {
                CellInput::Value(value) => value,
                CellInput::Clear => CellValue::Number(0.0),
                CellInput::Formula(_) => return Err(HostError::new(1004, "Invalid formula cache result")),
            };
            if let CellValue::Text(text) = &value {
                bytes = bytes.saturating_add(text.len());
                if bytes > super::MAX_CELL_TEXT_BYTES {
                    return Err(HostError::new(14, "VBA cell text budget exceeded"));
                }
            }
            Ok(value)
        };
        let mut count = 0;
        for ((sheet, row, column), result) in cells.iter().copied().zip(results) {
            let Some(result) = result else { continue };
            let data = self.sheet(sheet)?;
            if let Some(&old) = data.spills.get(&(row, column))
                && (matches!(result, Value::Array(_)) || super::range_count(old) > 1)
            {
                let size = |(low, high): (i32, i32)| usize::try_from(i64::from(high) - i64::from(low) + 1).unwrap_or(0);
                let (height, width) = match &result {
                    Value::Array(array) => match *array.bounds() {
                        [x] => (1, size(x)),
                        [y, x] => (size(y), size(x)),
                        _ => return Err(HostError::new(1004, "Invalid project spill dimensions")),
                    },
                    _ => (1, 1),
                };
                let len = height.saturating_mul(width);
                let prior = if super::active_spill(data, (row, column), old) { super::range_count(old) } else { 0 };
                if len == 0 || len > super::MAX_CELL_WRITES - self.writes - count || prior > super::MAX_CELL_WRITES as u64 {
                    return Err(HostError::new(7, "Project spill exceeds the VBA cell limit"));
                }
                let mut values = Vec::with_capacity(len);
                for r in 0..height as u32 {
                    for c in 0..width as u32 {
                        let item = fixed_formula_item(&result, r, c)?;
                        let value = cache_value(item, row + r, column + c)?;
                        values.push(value);
                    }
                }
                if prior > 0 {
                    spill_inputs.extend(super::range_cells(&[old]).map(|(r, c)| (sheet, r, c)));
                }
                spill_anchors.push((sheet, row, column));
                spills.push(ibis_doc_model::sheet_command::ExternalArray {
                    sheet, anchor: (row, column), columns: width, values,
                });
                calculated.push(sheet);
                count += len;
                continue;
            }
            let area = data.legacy_array_regions.get(&(row, column)).copied()
                .unwrap_or_else(|| corners(row, column, row, column));
            if super::range_count(area) > (super::MAX_CELL_WRITES - self.writes - count) as u64 {
                return Err(HostError::new(7, "Project formula output exceeds the VBA cell limit"));
            }
            for row in area.first_row..=area.last_row {
                for column in area.first_column..=area.last_column {
                    let mut cell = data.cell(row, column).cloned()
                        .ok_or_else(|| HostError::new(1004, "Missing project formula cell"))?;
                    let item = fixed_formula_item(&result, row - area.first_row, column - area.first_column)?;
                    let value = cache_value(item, row, column)?;
                    let style = data.styles.get(cell.style as usize)
                        .ok_or_else(|| HostError::new(1004, "Missing project formula style"))?;
                    cell.kind = CellKind::of(&value);
                    cell.text = display_text(&value, style, date1904);
                    cell.value = value;
                    if patches.last().is_none_or(|patch| patch.slide != sheet) {
                        patches.push(SheetPatch {
                            slide: sheet, cells: Vec::new(), styles: None, images: Vec::new(),
                            pending_formula_calculations: None,
                        });
                    }
                    let patch = patches.last_mut().expect("current worksheet patch");
                    patch.cells.push(CellSlot { row, column, cell: Some(cell) });
                    if data.formula_calculation_is_pending(row, column) {
                        let pending = patch.pending_formula_calculations.get_or_insert_with(|| data.pending_formula_calculations.clone());
                        std::sync::Arc::make_mut(pending).remove(&(row, column));
                    }
                    count += 1;
                }
            }
        }
        if patches.is_empty() && spills.is_empty() { return Ok(()) }
        calculated.extend(patches.iter().map(|patch| patch.slide));
        spill_inputs.extend(patches.iter().flat_map(|patch| {
            patch.cells.iter().map(|slot| (patch.slide, slot.row, slot.column))
        }));
        let mut commands = Vec::new();
        if !spills.is_empty() {
            commands.push(Command::Sheet(SheetCommand::CacheExternalArrays(spills)));
        }
        if !patches.is_empty() {
            commands.push(Command::Sheet(SheetCommand::Restore(patches)));
        }
        if refresh_dependents {
            // Preserve the other project cells in this cycle when refreshing
            // native dependencies between two successive VBA evaluations.
            spill_inputs.extend_from_slice(external_inputs);
            commands.push(Command::Sheet(SheetCommand::CalculateDependents {
                inputs: spill_inputs, spill_anchors,
            }));
        }
        let (result, downstream) = ibis_doc_model::sheet_command::observe_sheet_calculations(|| {
            self.staged.execute(commands.clone())
        });
        result.map_err(|e| HostError::new(1004, e.to_string()))?;
        self.writes += count;
        self.text_bytes = bytes;
        self.commands.extend(commands);
        // Native formulas can queue the same sheet before its project
        // functions run. Deliver a single notification after both caches.
        calculated.extend(downstream);
        for sheet in calculated {
            self.queue_calculation(sheet)?;
        }
        Ok(())
    }

    pub(super) fn evaluate(
        &mut self,
        worksheet: SlideId,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let Some(expr) = evaluate_expression(arguments)? else {
            return evaluate_error(CellError::Value);
        };
        self.evaluate_parsed(worksheet, &expr)
    }

    // Only explicit VBA Evaluate requests can enter this path. Merely opening,
    // displaying or recalculating a workbook must never activate a VBA project.
    pub(super) fn project_formula_calls(
        &mut self,
        worksheet: SlideId,
        arguments: &[Value],
        resolve: &mut dyn FnMut(&str) -> Option<usize>,
        emit: &mut dyn FnMut(usize, Vec<Option<Value>>),
        operation: &mut dyn FnMut(&'static str, Vec<Option<Value>>),
    ) -> Result<(), HostError> {
        if !matches!(arguments, [Value::Text(source)] if source.contains('(')) {
            return Ok(());
        }
        // Persisted formulas have already passed the worksheet parser and
        // do not use the much shorter Application.Evaluate text limit.
        let expr = match arguments {
            [Value::Text(formula)] if self.calculating_project.is_some() => parse(formula).ok(),
            _ => evaluate_expression(arguments)?,
        };
        if let Some(expr) = expr {
            check_project_depth(&expr)?;
            self.plan_project_call(worksheet, &expr, resolve, emit, operation)?;
        }
        Ok(())
    }

    fn plan_project_call(
        &mut self,
        worksheet: SlideId,
        expr: &Expr,
        resolve: &mut dyn FnMut(&str) -> Option<usize>,
        emit: &mut dyn FnMut(usize, Vec<Option<Value>>),
        operation: &mut dyn FnMut(&'static str, Vec<Option<Value>>),
    ) -> Result<bool, HostError> {
        let call_operands;
        let (operator, operands): (_, &[&Expr]) = match expr {
            Expr::Call { name, args } => match eager_function(name, args.len()) {
                Some(operator) => {
                    call_operands = args.iter().collect::<Vec<_>>();
                    (operator, &call_operands)
                }
                None => ("", &[]),
            },
            Expr::Binary(op, left, right) => {
                let Some((_, name)) = BINARY.iter().find(|(key, _)| key == op) else { return Ok(false) };
                (*name, &[left, right])
            }
            Expr::Neg(value) => ("neg", &[value]),
            Expr::Plus(value) => ("pos", &[value]),
            Expr::Percent(value) => ("percent", &[value]),
            _ => ("", &[]),
        };
        if !operands.is_empty() {
            let mut values = Vec::with_capacity(operands.len());
            for operand in operands {
                let nested = self.plan_project_call(worksheet, operand, resolve, emit, operation)?;
                values.push((!nested).then_some(*operand));
            }
            if values.iter().all(Option::is_some) {
                return Ok(false);
            }
            let arguments = values.into_iter().map(|item| match item {
                None => Ok(None),
                Some(Expr::Missing) => Ok(Some(Value::Missing)),
                Some(expr) => self.evaluate_parsed(worksheet, expr)?.map(Some)
                    .ok_or_else(|| HostError::new(1004, "Cannot resolve worksheet operand")),
            }).collect::<Result<Vec<_>, _>>()?;
            operation(operator, arguments);
            return Ok(true);
        }
        let Expr::Call { name, args } = expr else { return Ok(false) };
        // A fallback containing VBA must only be dispatched for the matching
        // cell error. Use the calculation engine to dereference cells and
        // distinguish #N/A from other errors without coercing the result.
        if matches!(name.as_str(), "IFERROR" | "IFNA")
            && let [value, fallback] = args.as_slice()
            && (stable_selector(value)
                || matches!(value, Expr::Call { name, args } if name == "NA" && args.is_empty()))
        {
            let check = Expr::Call {
                name: if name == "IFNA" { "ISNA" } else { "ISERROR" }.into(),
                args: vec![value.clone()],
            };
            if matches!(self.evaluate_parsed(worksheet, &check)?, Some(Value::Boolean(true))) {
                return self.plan_project_call(worksheet, fallback, resolve, emit, operation);
            }
            return Ok(false);
        }
        // Ask the engine to select a branch by ordinal, without evaluating
        // either VBA branch or reimplementing Excel's condition coercion.
        if ((name == "IF" && matches!(args.len(), 2 | 3))
            || (name == "CHOOSE" && (2..=255).contains(&args.len())))
            && stable_selector(&args[0])
        {
            let selector = Expr::Call {
                name: name.clone(),
                args: std::iter::once(args[0].clone())
                    .chain((1..args.len()).map(|index| Expr::Number(index as f64)))
                    .collect(),
            };
            if let Some(Value::Double(index)) = self.evaluate_parsed(worksheet, &selector)?
                && index >= 1.0
                && let Some(chosen) = args.get(index as usize)
            {
                return self.plan_project_call(worksheet, chosen, resolve, emit, operation);
            }
            return Ok(false);
        }
        // Emit branch dependencies separately. The interpreter visits only
        // the selected subtree, even for nested calls with side effects.
        if conditional_operator(name, args.len())
            && let Some(info) = ibis_calc::functions::table::function_info(name)
        {
            let mut values = Vec::with_capacity(args.len());
            for arg in args {
                values.push(if self.plan_project_call(worksheet, arg, resolve, emit, operation)? {
                    None
                } else {
                    Some(arg)
                });
            }
            if values.iter().all(Option::is_some) {
                return Ok(false);
            }
            let arguments = values.into_iter().map(|item| match item {
                None => Ok(None),
                Some(Expr::Missing) => Ok(Some(Value::Missing)),
                Some(expr) => self.evaluate_parsed(worksheet, expr)?.map(Some)
                    .ok_or_else(|| HostError::new(1004, "Cannot resolve worksheet alternative")),
            }).collect::<Result<Vec<_>, _>>()?;
            operation(info.name, arguments);
            return Ok(true);
        }
        // All other built-ins stay in the calculation engine.
        if name.contains(['.', '!', '[', ']'])
            || ibis_calc::functions::table::function_info(name).is_some()
            || ibis_calc::functions::lookup(name).is_some()
            || self.staged.presentation().workbook.as_ref().is_some_and(|book| {
                book.names.iter().any(|entry| entry.name.eq_ignore_ascii_case(name))
            })
        {
            return Ok(false);
        }
        let Some(slot) = resolve(name) else { return Ok(false) };
        let mut values = Vec::with_capacity(args.len());
        for arg in args {
            values.push(if matches!(arg, Expr::Missing) {
                Some(Value::Missing)
            } else if self.plan_project_call(worksheet, arg, resolve, emit, operation)? {
                None
            } else {
                Some(self.evaluate_parsed(worksheet, arg)?.ok_or_else(|| {
                    HostError::new(1004, "Cannot resolve worksheet function argument")
                })?)
            });
        }
        emit(slot, values);
        Ok(true)
    }

    pub(super) fn project_formula_operation(
        &mut self,
        worksheet: SlideId,
        operator: &str,
        values: &[Value],
    ) -> Result<Value, HostError> {
        let mut remaining = MAX_RANGE_INSPECT_CELLS as usize;
        let mut operand = |value| self.function_argument(value, &mut remaining, super::worksheet_functions::scalar_argument)
            .map(Box::new);
        let invalid = || HostError::new(1004, "Invalid worksheet expression operation");
        let expr = match (operator, values) {
            ("neg", [value]) => Expr::Neg(operand(value)?),
            ("pos", [value]) => Expr::Plus(operand(value)?),
            ("percent", [value]) => Expr::Percent(operand(value)?),
            (name, args) if eager_function(name, args.len()).is_some() || conditional_operator(name, args.len()) => Expr::Call {
                name: name.into(),
                args: args.iter().map(|arg| operand(arg).map(|expr| *expr)).collect::<Result<_, _>>()?,
            },
            (_, [left, right]) => {
                let &(op, _) = BINARY.iter().find(|(_, name)| *name == operator).ok_or_else(invalid)?;
                Expr::Binary(op, operand(left)?, operand(right)?)
            }
            _ => return Err(invalid()),
        };
        self.evaluate_parsed(worksheet, &expr)?.ok_or_else(invalid)
    }

    fn evaluate_parsed(&mut self, worksheet: SlideId, expr: &Expr) -> Result<Option<Value>, HostError> {
        let mut book = BookView::new(self.staged.presentation());
        self.ranges.opened_workbooks.attach_open_workbooks(&mut book);
        let sheet = book
            .index_of_slide(worksheet)
            .ok_or_else(|| HostError::new(1004, "Evaluate worksheet is unavailable"))?;
        let (row, column) = self
            .selection
            .as_ref()
            .filter(|selection| selection.worksheet == worksheet)
            .map_or((0, 0), |selection| (selection.row, selection.column));
        let mut context = Ctx::new(&book, &Stored, sheet, row, column);
        let result = context.eval(expr);
        if context.unsupported || context.image.is_some() {
            return evaluate_error(CellError::Name);
        }
        match result {
            CalcValue::Ref(areas) => {
                let Some(first) = areas.first() else {
                    return evaluate_error(CellError::Null);
                };
                if areas.len() > MAX_RANGE_AREAS {
                    return Err(HostError::new(1004, "Evaluate range has too many areas"));
                }
                if areas
                    .iter()
                    .any(|area| area.sheet != first.sheet || area.last_sheet != first.sheet)
                {
                    return evaluate_error(CellError::Ref);
                }
                let ranges = areas
                    .iter()
                    .map(|area| {
                        corners(
                            area.first_row,
                            area.first_column,
                            area.last_row,
                            area.last_column,
                        )
                    })
                    .collect();
                if let Some((name, sheet)) = book.open_workbook_sheet(first.sheet) {
                    let name = name.to_owned();
                    return self.ranges.opened_workbooks.evaluated_range(&name, sheet, ranges);
                }
                let Some(worksheet) = book.worksheet_id(first.sheet) else {
                    return evaluate_error(CellError::Ref);
                };
                self.register_range(worksheet, ranges.into(), RangeView::Cells)
            }
            value => evaluate_scalar(value),
        }
    }
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank};

    use super::super::run_workbook_macro;

    #[test]
    fn vba_project_formula_depth_counts_operators_and_independent_arguments() {
        let check = |text: &str| super::check_project_depth(&super::parse(text).unwrap());
        check(&format!("Custom(){}", "+1".repeat(128))).unwrap();
        assert!(check(&format!("Custom(){}", "+1".repeat(129))).is_err());
        check(&format!("SUM({}Custom())", "1,".repeat(150))).unwrap();
    }

    #[test]
    fn vba_evaluate_calls_only_public_project_functions_in_the_running_session() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Private calls As Long
Public Function Scaled(ByVal inputValue As Long, Optional ByVal factor As Long = 3) As Long
    calls = calls + 1
    Scaled = inputValue * factor
End Function
Public Function RangeLabel(ByVal inputRange As Range) As String
    RangeLabel = inputRange.Address
End Function
Public Function InspectReference(ByVal item As Variant) As String
    InspectReference = TypeName(item)
End Function
Private Function HiddenValue() As Long
    calls = 99
End Function
Public Sub SideEffect()
    calls = 98
End Sub
Public Function Sum(ByVal ignored As Long) As Long
    calls = 97
End Function
Sub Probe()
    Range("B1").Value2 = 5
    Debug.Print Evaluate("Scaled(2+3)"), Application.Evaluate(Name:="=Scaled(B1+1, 4)")
    Debug.Print Worksheets(1).Evaluate("RangeLabel(A1:B2)"), [Scaled(2)]
    Debug.Print IsError(Evaluate("HiddenValue()")), IsError(Evaluate("SideEffect()"))
    Debug.Print Evaluate("SUM(1,2)"), calls
    Debug.Print Evaluate("Scaled(B1)"), Evaluate("RangeLabel(B1)"), Evaluate("InspectReference(B1)")
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["15\t24", "$A$1:$B$2\t6", "True\tTrue", "3\t3", "15\t$B$1\tRange"]);
    }

    #[test]
    fn vba_evaluate_nested_calls_preserve_argument_order_and_skip_inactive_if_branches() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Private history As String
Function Tag(ByVal n As Long) As Long
    history = history & CStr(n)
    Tag = n
End Function
Function JoinDigits(ByVal a As Long, ByVal b As Long) As Long
    JoinDigits = a * 10 + b
End Function
Sub Probe()
    Range("B1").Value2 = 2
    Debug.Print Evaluate("JoinDigits(Tag(1),JoinDigits(Tag(B1),Tag(3)))"), history
    Debug.Print [JoinDigits(Tag(4),Tag(5))], history
    Debug.Print Worksheets(1).Evaluate("Tag(IF(TRUE,6,Tag(9)))"), history
    Debug.Print Evaluate("IF(B1=2,Tag(7),Tag(9))"), history
    Debug.Print Evaluate("Tag(IF(FALSE,Tag(9),Tag(8)))"), history
    Debug.Print Evaluate("CHOOSE(B1,Tag(1),Tag(9))"), history
    Debug.Print Evaluate("IF(FALSE,Tag(3))"), history
    Debug.Print IsError(Evaluate("IF(1/0,Tag(1),Tag(2))")), history
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, [
            "33\t123", "45\t12345", "6\t123456",
            "7\t1234567", "8\t123456788", "9\t1234567889",
            "False\t1234567889", "True\t1234567889",
        ]);
    }

    #[test]
    fn vba_project_iteration_observes_array_children_after_the_anchor_converges() {
        for assignment in [r#"Range("A1:B1").FormulaArray"#, r#"Range("A1").Formula2"#] {
            let mut document = Document::new(blank(Kind::Workbook));
            let sheet = document.presentation().slides[0].id;
            let source = r#"
Private calls As Long
Function AdvancingPair(ByVal n As Double) As Variant
    calls = calls + 1
    AdvancingPair = Array(n * 0, calls)
End Function
Sub Probe()
    Application.Calculation = xlCalculationManual
    Application.Iteration = True
    Application.MaxIterations = 3
    TARGET = "=AdvancingPair(A1)"
    Application.CalculateFull
    Debug.Print Range("A1").Value2, Range("B1").Value2, calls
End Sub
"#.replace("TARGET", assignment);
            let run = run_workbook_macro(&mut document, sheet, &source, "Probe", &[]).unwrap();
            assert_eq!(run.immediate_output, ["0\t3\t3"], "{assignment}");
            assert!(document.undo());
            assert!(document.redo());
        }
    }

    #[test]
    fn vba_project_iteration_full_calculation_orders_native_peers_and_propagates_the_last_value() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Private reads As Long
Function AdvanceOne(ByVal n As Double) As Double
    AdvanceOne = n + 1
End Function
Function ReadFinal(ByVal n As Double) As Double
    reads = reads + 1
    ReadFinal = n
End Function
Sub Probe()
    Application.Calculation = xlCalculationManual
    Application.Iteration = True
    Application.MaxIterations = 3
    Range("A1").Formula = "=C1+1"
    Range("B1").Formula = "=AdvanceOne(A1)"
    Range("C1").Formula = "=B1+1"
    Range("D1").Formula = "=C1*2"
    Range("E1").Formula = "=ReadFinal(D1)"
    Application.CalculateFull
    Debug.Print Range("A1").Value2, Range("B1").Value2, Range("C1").Value2, Range("D1").Value2, Range("E1").Value2, reads
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["7\t8\t9\t18\t18\t1"]);
        assert!(document.undo());
        assert!(document.redo());
    }

    #[test]
    fn vba_project_iteration_discovers_new_spill_readers_of_earlier_cycle_members() {
        for producer in ["=Pair(G1)", "=SEQUENCE(1,2,G1+1)"] {
            let mut document = Document::new(blank(Kind::Workbook));
            let sheet = document.presentation().slides[0].id;
            let source = r#"
Function Pair(ByVal n As Double) As Variant
    Pair = Array(n + 1, n + 2)
End Function
Function IncOne(ByVal n As Double) As Double
    IncOne = n + 1
End Function
Sub Probe()
    Application.Calculation = xlCalculationManual
    Application.Iteration = True
    Application.MaxIterations = 3
    Range("B1").Formula = "=IncOne(E1)"
    Range("D1").Formula2 = "PRODUCER"
    Range("G1").Formula = "=IncOne(D1)"
    Application.CalculateFull
    Debug.Print Range("B1").Value2, Range("D1").Value2, Range("E1").Value2, Range("G1").Value2
End Sub
"#.replace("PRODUCER", producer);
            let run = run_workbook_macro(&mut document, sheet, &source, "Probe", &[]).unwrap();
            assert_eq!(run.immediate_output, ["7\t5\t6\t6"], "{producer}");
            assert!(document.undo());
            assert!(document.redo());
        }
    }

    #[test]
    fn vba_project_iteration_does_not_restart_when_a_peer_reads_its_own_spill_child() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Private calls As Long
Function Advance(ByVal n As Double) As Double
    calls = calls + 1
    Advance = n + 1
End Function
Sub Probe()
    Application.Calculation = xlCalculationManual
    Application.Iteration = True
    Application.MaxIterations = 3
    Range("D1").Formula2 = "=SEQUENCE(1,2,G1+1)"
    Range("G1").Formula = "=Advance(D1+E1)"
    Application.CalculateFull
    Debug.Print calls, Range("D1").Value2, Range("E1").Value2, Range("G1").Value2
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["3\t13\t14\t28"]);
    }

    #[test]
    fn vba_project_iteration_publishes_native_spills_to_dependents() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Function AdvanceOne(ByVal n As Double) As Double
    AdvanceOne = n + 1
End Function
Sub Probe()
    Application.Calculation = xlCalculationManual
    Application.Iteration = True
    Application.MaxIterations = 3
    Range("A1").Formula = "=AdvanceOne(B1)"
    Range("B1").Formula2 = "=SEQUENCE(1,2,A1+1)"
    Range("D1").Formula = "=C1*10"
    Application.CalculateFull
    Debug.Print Range("A1").Value2, Range("B1").Value2, Range("C1").Value2, Range("D1").Value2
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["5\t6\t7\t70"]);
        assert!(document.undo());
        assert!(document.redo());
    }

    #[test]
    fn vba_project_iteration_interleaves_native_range_members_and_preserves_manual_scope() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Function AdvanceOne(ByVal n As Double) As Double
    AdvanceOne = n + 1
End Function
Sub Probe()
    Application.Calculation = xlCalculationManual
    Application.Iteration = True
    Application.MaxIterations = 3
    Range("D1").Value2 = 41
    Range("E1").Formula = "=D1+1"
    Range("E1").Calculate
    Range("A1").Formula = "=C1+1"
    Range("B1").Formula = "=AdvanceOne(A1)"
    Range("C1").Formula = "=B1+1"
    Range("D1").Formula = "=C1*2"
    Range("A1:D1").Calculate
    Debug.Print Range("A1").Value2, Range("B1").Value2, Range("C1").Value2, Range("D1").Value2
    Debug.Print Range("E1").Value2
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["7\t8\t9\t18", "42"]);
        assert!(document.undo());
        assert!(document.redo());
    }

    #[test]
    fn vba_project_iteration_uses_the_latest_peer_and_keeps_independent_cycles_separate() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Private hits As Long
Function AdvanceByOne(ByVal n As Double) As Double
    AdvanceByOne = n + 1
End Function
Function AtRest(ByVal n As Double) As Double
    hits = hits + 1
    AtRest = n
End Function
Sub Probe()
    Application.Calculation = xlCalculationManual
    Application.Iteration = True
    Application.MaxIterations = 3
    Range("A1").Formula = "=AdvanceByOne(B1)"
    Range("B1").Formula = "=AdvanceByOne(A1)"
    Range("C1").Formula = "=AtRest(C1)"
    Range("D1").Formula = "=B1*2"
    Application.CalculateFull
    Debug.Print Range("A1").Value2, Range("B1").Value2, Range("D1").Value2, hits
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["5\t6\t12\t1"]);
    }

    #[test]
    fn vba_project_iteration_limits_each_cycle_and_runs_dependents_once() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Private calls As Long
Function Halfway(ByVal x As Double) As Double
    Halfway = (x + 10) / 2
End Function
Function Counted(ByVal x As Double) As Double
    calls = calls + 1
    Counted = x + 1
End Function
Sub Probe()
    Application.Calculation = xlCalculationManual
    Application.Iteration = True
    Application.MaxIterations = 3
    Application.MaxChange = 0.01
    Range("A1").Formula = "=Halfway(A1)"
    Range("B1").Formula = "=Counted(A1)"
    Application.CalculateFull
    Debug.Print Range("A1").Value2, Range("B1").Value2, calls
    Application.MaxChange = 1
    Application.CalculateFull
    Debug.Print Range("A1").Value2, Range("B1").Value2, calls
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["8.75\t9.75\t1", "9.375\t10.375\t2"]);
        assert!(document.undo());
        assert!(document.redo());
    }

    #[test]
    fn vba_project_spill_children_order_other_project_calls_before_and_after_native_bridges() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Function Pair(ByVal n As Long) As Variant
    Pair = Array(n, n + 1)
End Function
Function ReadChild(ByVal n As Long) As Long
    ReadChild = n + 10
End Function
Sub Probe()
    Application.Calculation = xlCalculationManual
    Range("A1").Value2 = 1
    Range("D1").Formula2 = "=Pair(A1)"
    Application.CalculateFull
    Range("B1").Formula = "=ReadChild(E1)"
    Range("C1").Formula = "=ReadChild(F1)"
    Range("F1").Formula = "=E1*2"
    Range("A1").Value2 = 4
    Application.CalculateFull
    Debug.Print Range("B1").Value2, Range("C1").Value2
    Range("A1").Value2 = 6
    Range("B1:F1").Calculate
    Debug.Print Range("B1").Value2, Range("C1").Value2
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["15	20", "17	24"]);
    }

    #[test]
    fn vba_project_auto_calculation_follows_chained_spill_children_and_native_bridges() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Function Pair(ByVal n As Long) As Variant
    Pair = Array(n, n + 1)
End Function
Function ReadChild(ByVal n As Long) As Long
    ReadChild = n + 10
End Function
Sub Probe()
    Range("A1").Value2 = 1
    Range("H1").Formula2 = "=Pair(A1)"
    Range("D1").Formula2 = "=Pair(I1)"
    Range("F1").Formula = "=E1*2"
    Range("B1").Formula = "=ReadChild(E1)"
    Range("C1").Formula = "=ReadChild(F1)"
    Range("A1").Value2 = 4
    Debug.Print Range("B1").Value2, Range("C1").Value2
    Range("A1").Value2 = 6
    Debug.Print Range("B1").Value2, Range("C1").Value2
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["16\t22", "18\t26"]);
    }

    #[test]
    fn vba_project_expanding_spill_reaches_readers_without_repeating_volatile_functions() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Private calls As Long
Function Grow(ByVal n As Long) As Variant
    If n = 0 Then
        Grow = 0
    Else
        Grow = Array(n, n + 1)
    End If
End Function
Function Tick() As Long
    Application.Volatile
    calls = calls + 1
    Tick = calls
End Function
Function PlusTen(ByVal n As Long) As Long
    PlusTen = 10 + n
End Function
Sub Probe()
    Range("A1").Value2 = 0
    Range("D1").Formula2 = "=Grow(A1)"
    Range("B1").Formula = "=PlusTen(E1)"
    Range("G1").Formula = "=Tick()"
    calls = 0
    Range("A1").Value2 = 4
    Debug.Print Range("B1").Value2, calls
    Range("A1").Value2 = 0
    Debug.Print Range("B1").Value2, calls
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["15\t1", "10\t2"]);
    }

    #[test]
    fn vba_project_manual_growth_limits_new_dependencies_to_the_requested_scope() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Function Pair(ByVal n As Long) As Variant
    Pair = Array(n, n + 1)
End Function
Function ReadChild(ByVal n As Long) As Long
    ReadChild = n + 10
End Function
Sub Probe()
    Application.Calculation = xlCalculationManual
    Range("A1").Value2 = 4
    Range("B1").Formula = "=ReadChild(E1)"
    Range("C1").Formula = "=E1*2"
    Range("G1").Formula = "=ReadChild(E1)"
    Application.CalculateFull
    Range("D1").Formula2 = "=Pair(A1)"
    Range("B1:E1").Calculate
    Debug.Print Range("B1").Value2, Range("C1").Value2, Range("G1").Value2
    Range("B2").Formula = "=ReadChild(E2)"
    Range("D2").Formula2 = "=Pair(A1)"
    Application.CalculateFull
    Debug.Print Range("B2").Value2, Range("G1").Value2
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["15\t10\t10", "15\t15"]);
    }

    #[test]
    fn vba_project_spills_can_exchange_a_cell_in_one_recalculation() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Function DownPair(ByVal n As Long) As Variant
    Dim pair(1 To 2, 1 To 1) As Long
    pair(1, 1) = 1
    pair(2, 1) = 2
    If n = 0 Then
        DownPair = 1
    Else
        DownPair = pair
    End If
End Function
Function AcrossPair(ByVal n As Long) As Variant
    If n = 0 Then
        AcrossPair = Array(7, 8)
    Else
        AcrossPair = 7
    End If
End Function
Sub Probe()
    Application.Calculation = xlCalculationManual
    Range("A1").Value2 = 0
    Range("D1").Formula2 = "=DownPair(A1)"
    Range("C2").Formula2 = "=AcrossPair(A1)"
    Range("F1").Formula = "=D2+10"
    Application.CalculateFull
    Debug.Print Range("D2").Value2, Range("F1").Value2
    Range("A1").Value2 = 1
    Application.CalculateFull
    Debug.Print Range("D2").Value2, Range("F1").Value2, Range("D2").SpillParent.Address
    Range("A1").Value2 = 0
    Application.CalculateFull
    Debug.Print Range("D2").Value2, Range("F1").Value2, Range("D2").SpillParent.Address
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["8\t18", "2\t12\t$D$1", "8\t18\t$C$2"]);
        assert!(document.undo());
        assert!(document.redo());
        let data = ibis_doc_model::sheet_calc::worksheet_by_id(document.presentation(), sheet).unwrap();
        assert_eq!(data.cell(1, 3).unwrap().value, ibis_doc_model::CellValue::Number(8.0));
    }

    #[test]
    fn vba_project_dynamic_spill_updates_dependents_shrinks_and_protects_blockers() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Function PairOf(ByVal n As Long) As Variant
    If n = 0 Then
        PairOf = 0
    Else
        PairOf = Array(n, n + 1)
    End If
End Function
Sub Probe()
    Range("A1").Value2 = 2
    Range("F1").Formula = "=D1+1"
    Range("C1").Formula2 = "=PairOf(A1)"
    Debug.Print Range("C1").HasSpill, Range("D1").Value2, Range("F1").Value2
    Range("A1").Value2 = 0
    Debug.Print Range("C1").HasSpill, IsEmpty(Range("D1").Value2), Range("F1").Value2
    Range("D1").Value2 = 99
    Range("A1").Value2 = 8
    Debug.Print IsError(Range("C1").Value2), Range("D1").Value2
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["True\t3\t4", "False\tTrue\t1", "True\t99"]);
    }

    #[test]
    fn vba_project_cse_refreshes_two_dimensional_bounds_and_dependent_values() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Function Numbers(ByVal n As Long) As Variant
    Dim values(-1 To 0, 3 To 4) As Long
    values(-1, 3) = n
    values(-1, 4) = n + 1
    values(0, 3) = n + 2
    values(0, 4) = n + 3
    Numbers = values
End Function
Sub Probe()
    Range("A1").Value2 = 10
    Range("E1").Formula = "=C3+1"
    Range("B2:C3").FormulaArray = "=Numbers(A1)"
    Debug.Print Range("B2").Value2, Range("C2").Value2, Range("B3").Value2, Range("C3").Value2, Range("E1").Value2
    Range("A1").Value2 = 20
    Debug.Print Range("C3").Value2, Range("E1").Value2
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["10\t11\t12\t13\t14", "23\t24"]);
    }

    #[test]
    fn vba_project_cse_formula_publishes_array_with_caller_and_preserves_region() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Private site As String
Function PairValues(ByVal n As Long) As Variant
    site = Application.Caller.Address
    PairValues = Array(n, n + 1)
End Function
Sub Probe()
    Application.Calculation = xlCalculationManual
    Range("A1").Value2 = 4
    Range("B2:D3").FormulaArray = "=PairValues(A1)"
    Application.CalculateFull
    Debug.Print site, Range("B2").Value2, Range("C3").Value2, IsError(Range("D3").Value2)
    Debug.Print Range("C3").CurrentArray.Address
    Range("A1").Value2 = 7
    Range("B2:D3").Calculate
    Debug.Print Range("B3").Value2, Range("C2").Value2
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["$B$2:$D$3\t4\t5\tTrue", "$B$2:$D$3", "7\t8"]);
        assert!(document.undo());
        assert!(document.redo());
        let data = ibis_doc_model::sheet_calc::worksheet_by_id(document.presentation(), sheet).unwrap();
        assert_eq!(data.legacy_array_regions[&(1, 1)], super::corners(1, 1, 2, 3));
        assert_eq!(data.cell(2, 3).unwrap().value, ibis_doc_model::CellValue::Error(ibis_doc_model::CellError::NA));
    }

    #[test]
    fn vba_application_volatile_refreshes_on_unrelated_changes_until_disabled_or_replaced() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Private hits As Long
Function Tick(ByVal enabled As Long) As Long
    hits = hits + 1
    If enabled = 0 Then
        Application.Volatile Volatile:=False
    Else
        Application.Volatile
    End If
    Tick = hits
End Function
Function Stable() As Long
    hits = hits + 1
    Stable = hits
End Function
Sub Probe()
    Application.Volatile
    Range("A1").Value2 = 1
    Range("B1").Formula = "=Tick(A1)"
    Range("D1").Value2 = 10
    Debug.Print hits, Range("B1").Value2
    Range("A1").Value2 = 0
    Range("D1").Value2 = 20
    Debug.Print hits, Range("B1").Value2
    Range("A1").Value2 = 1
    Range("B1").Formula = "=Stable()"
    Range("D1").Value2 = 30
    Debug.Print hits, Range("B1").Value2
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["2\t2", "3\t3", "5\t5"]);
    }

    #[test]
    fn vba_application_caller_tracks_each_formula_and_restores_automatic_macro_context() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Function WhereAmI() As String
    WhereAmI = Application.Caller.Address
End Function
Sub Auto_Open()
    Debug.Print Application.Caller = ThisWorkbook.Name
End Sub
Sub Probe()
    Debug.Print IsError(Application.Caller)
    ThisWorkbook.RunAutoMacros xlAutoOpen
    Debug.Print IsError(Application.Caller)
    Application.Calculation = xlCalculationManual
    Range("C2").Formula = "=WhereAmI()"
    Range("F3").Formula = "=WhereAmI()"
    Application.CalculateFull
    Debug.Print Range("C2").Value2, Range("F3").Value2, IsError(Application.Caller)
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["True", "True", "True", "$C$2\t$F$3\tTrue"]);
    }

    #[test]
    fn vba_calculate_project_cells_manual_recalculates_only_selected_native_dependents() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Function StepUp(ByVal n As Long) As Long
    StepUp = n + 1
End Function
Sub Probe()
    Application.Calculation = xlCalculationManual
    Range("A1").Value2 = 2
    Range("B1").Formula = "=StepUp(C1)"
    Range("C1").Formula = "=D1*2"
    Range("D1").Formula = "=StepUp(A1)"
    Range("E1").Formula = "=B1*2"
    Range("F1").Formula = "=E1*2"
    Application.CalculateFull
    Range("A1").Value2 = 4
    Range("B1:E1").Calculate
    Debug.Print Range("B1").Value2, Range("E1").Value2, Range("F1").Value2
    ActiveSheet.Calculate
    Debug.Print Range("F1").Value2
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["11\t22\t28", "44"]);
    }

    #[test]
    fn vba_calculate_project_cells_row_major_interleaves_native_segments() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Function StepUp(ByVal n As Long) As Long
    StepUp = n + 1
End Function
Sub Probe()
    Application.Calculation = xlCalculationManual
    Range("A1").Value2 = 3
    Range("B1").Formula = "=A1*2"
    Range("C1").Formula = "=StepUp(B1)"
    Range("D1").Formula = "=C1*2"
    Range("E1").Formula = "=StepUp(D1)"
    Range("F1").Formula = "=E1*2"
    Range("B1:F1").CalculateRowMajorOrder
    Debug.Print Range("C1").Value2, Range("E1").Value2, Range("F1").Value2
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["7\t15\t30"]);
    }

    #[test]
    fn vba_calculate_project_cells_row_major_uses_prior_values_for_forward_references() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = include_str!("../../../ibis-vba/tests/fixtures/project_row_major.bas");
        let run = run_workbook_macro(&mut document, sheet, source, "ProjectRowMajorParity", &[]).unwrap();
        assert_eq!(run.immediate_output, ["4524\t6\t3", "6\t6"]);
    }

    #[test]
    fn vba_calculate_project_cells_chain_uses_updated_inputs_in_reverse_column_order() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Private calls As String
Function Bump(ByVal n As Long) As Long
    calls = calls & CStr(n)
    Bump = n + 1
End Function
Sub Probe()
    Application.Calculation = xlCalculationManual
    Range("D1").Value2 = 1
    Range("C1").Formula = "=Bump(D1)"
    Range("B1").Formula = "=C1*2"
    Range("A1").Formula = "=Bump(B1)"
    Application.CalculateFull
    Debug.Print calls, Range("A1").Value2, Range("B1").Value2, Range("C1").Value2
    Range("B1").Formula = "=Bump(C1)"
    calls = ""
    Range("A1:C1").Calculate
    Debug.Print calls, Range("A1").Value2
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["14\t5\t4\t2", "123\t4"]);
    }

    #[test]
    fn vba_calculate_project_cells_distinguishes_stored_formulas_from_evaluate_text() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Private hits As Long
Function Marked(ByVal n As Long) As Long
    hits = hits + 1
    Marked = n
End Function
Sub Probe()
    Dim formula As String
    Range("A1").Value2 = 4
    Range("B1").Formula = "=SUM(2,Marked(A1)*3)"
    Debug.Print Range("B1").Value2, hits
    Range("B2").Formula = "=IF(Marked(1),Marked(5),Marked(9))"
    Debug.Print Range("B2").Value2, hits
    Range("B3").Formula = "=LEN(""Marked(0)"")"
    Debug.Print Range("B3").Value2, hits
    formula = "Marked(" & Space$(260) & "6)"
    Range("B4").Formula = "=" & formula
    Debug.Print Range("B4").Value2, hits
    On Error Resume Next
    Debug.Print Evaluate(formula)
    Debug.Print Err.Number, hits
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["14\t1", "5\t3", "9\t3", "6\t4", "1004\t4"]);
    }

    #[test]
    fn vba_calculate_project_cells_publish_before_sheet_and_workbook_notifications() {
        use super::super::{WorkbookEventRuntime, WorkbookExecution, WorkbookMacro};
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let mut runner = WorkbookMacro::load(r#"
Function Triple(ByVal n As Long) As Long
    Triple = n * 3
End Function
Sub Probe()
    Range("A1").Value2 = 2
    Range("B1").Formula = "=Triple(A1)"
    Range("A1").Value2 = 3
    ActiveSheet.Calculate
End Sub
"#).unwrap();
        let mut handlers = std::collections::BTreeMap::from([(sheet, WorkbookMacro::load(
            "Sub Worksheet_Calculate()\nDebug.Print \"sheet\", Range(\"B1\").Value2\nEnd Sub"
        ).unwrap())]);
        let mut workbook = WorkbookMacro::load(
            "Sub Workbook_SheetCalculate(ByVal Sh As Object)\nDebug.Print \"book\", Sh.Range(\"B1\").Value2\nEnd Sub"
        ).unwrap();
        let run = WorkbookEventRuntime::default().dispatch(
            &mut document, sheet,
            WorkbookExecution::Procedure {
                runner: &mut runner, procedure: "Probe", form: None, arguments: &mut [],
            },
            &mut handlers, Some(&mut workbook), &mut true,
        ).unwrap();
        assert_eq!(run.immediate_output, [
            "sheet\t6", "book\t6", "sheet\t9", "book\t9", "sheet\t9", "book\t9",
        ]);
    }

    #[test]
    fn vba_calculate_project_cells_updates_automatic_dependents_without_event_permission() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = include_str!("../../../ibis-vba/tests/fixtures/project_cells_parity.bas");
        let run = run_workbook_macro(&mut document, sheet, source, "ProjectCellsParity", &[]).unwrap();
        assert_eq!(run.immediate_output, [
            "entered\t1\t6\t7", "unrelated\t1", "changed\t2\t10\t11",
            "manual\t2\t10\t11", "range\t3\t12\t11", "full\t4\t12\t13",
        ]);
    }

    #[test]
    fn vba_calculate_project_cells_rejects_writes_and_releases_the_guard_on_failure() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Function Mutate()
    Range("A1").Value2 = 88
    Mutate = 10
End Function
Private Function Hidden()
    Range("A1").Value2 = 99
End Function
Function SafeText()
    SafeText = "=1+2"
End Function
Sub Probe()
    Application.Calculation = xlCalculationManual
    Range("A1").Value2 = 7
    Range("B1").Formula = "=Mutate()"
    Range("B2").Formula = "=Hidden()"
    Range("B3").Formula = "=SafeText()"
    On Error Resume Next
    Range("B1").Calculate
    Debug.Print Err.Number, Range("A1").Value2
    On Error GoTo 0
    Range("A1").Value2 = 8
    Range("B2:B3").Calculate
    Debug.Print Range("A1").Value2, Range("B3").Value2, Range("B3").Formula
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["1004\t7", "8\t=1+2\t=SafeText()"]);
    }

    #[test]
    fn vba_calculate_project_cells_keeps_hidden_sheet_cache_after_save_and_undo() {
        use ibis_doc_model::{CellValue, Command, SheetCommand, sheet_calc::{worksheet_by_id, worksheet_tabs}};
        use ibis_formats::{blank_file, open};
        let workbook = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let sheet = document.presentation().slides[0].id;
        let other = document.ids().new_slide_id();
        let shape = document.ids().new_shape_id();
        document.execute(vec![
            Command::Sheet(SheetCommand::AddSheet { index: 1, name: "Other".into(), sheet: other, shape }),
            Command::Sheet(SheetCommand::HideSheet { sheet: other, index: 1, hidden: true, shape }),
        ]).unwrap();
        let source = r#"
Function Gross(ByVal n As Double) As Double
    Gross = n * 1.5
End Function
Sub Probe()
    Application.Calculation = xlCalculationManual
    Range("A1").Value2 = 4
    Range("B1").Formula = "=Gross(A1)"
    With Worksheets("Other")
        .Range("A1").Value2 = 7
        .Range("B1").NumberFormat = "0.00"
        .Range("B1").Formula = "=Gross(A1)"
    End With
    Application.CalculateFullRebuild
    Debug.Print Range("B1").Value2, Worksheets("Other").Range("B1").Value2
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["6\t10.5"]);
        assert!(document.undo());
        assert!(worksheet_by_id(document.presentation(), other).unwrap().cell(0, 1).is_none());
        assert!(document.redo());
        let bytes = workbook.source.save(document.presentation(), Default::default()).unwrap();
        let reopened = open(bytes).unwrap();
        let hidden = worksheet_tabs(&reopened.presentation)
            .find_map(|(id, name)| (name == "Other").then_some(id).flatten()).unwrap();
        let cached = worksheet_by_id(&reopened.presentation, hidden).unwrap().cell(0, 1).unwrap();
        assert_eq!(cached.value, CellValue::Number(10.5));
        assert_eq!(cached.formula.as_deref(), Some("Gross(A1)"));
        assert_eq!(cached.text, "10.50");
    }

    #[test]
    fn vba_calculate_project_cells_preserves_formula_scope_state_and_undo() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Private hits As Long
Function Twice(ByVal n As Long) As Long
    hits = hits + 1
    Twice = n * 2
End Function
Sub Probe()
    Application.Calculation = xlCalculationManual
    Range("A1").Value2 = 9
    Range("B1").Formula = "=Twice(A1)"
    Range("B2").Formula = "=Twice(7)"
    Range("B1").Calculate
    Debug.Print hits, Range("B1").Value2, Range("B1").Formula
    Range("A1").Value2 = 11
    ActiveSheet.Calculate
    Debug.Print hits, Range("B1").Value2, Range("B2").Value2
    Range("A1").Value2 = 12
    Application.CalculateFull
    Debug.Print hits, Range("B1").Value2
    Calculate
    Debug.Print hits, Range("B2").Value2
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, ["1\t18\t=Twice(A1)", "3\t22\t14", "5\t24", "7\t14"]);
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
        assert!(ibis_doc_model::sheet_calc::sheet_of_slide(&document.presentation().slides[0]).unwrap().cell(0, 1).is_none());
    }

    #[test]
    fn vba_evaluate_project_branch_calls_are_lazy_and_ordered() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Private history As String
Function Hit(ByVal n As Long)
    history = history & CStr(n)
    If n = 0 Then
        Hit = CVErr(2042)
    Else
        Hit = n
    End If
End Function
Sub Probe()
    Debug.Print Evaluate("IF(Hit(1),Hit(2),Hit(9))"), history
    Debug.Print Evaluate("CHOOSE(Hit(2),Hit(9),IFNA(Hit(0),Hit(3)))"), history
    Debug.Print Evaluate("Hit(4)+IFERROR(Hit(5),Hit(9))+Hit(6)"), history
    Debug.Print Evaluate("IF(Hit(7)<0,Hit(9))"), history
    Debug.Print IsError(Evaluate("CHOOSE(Hit(8),Hit(9))")), history
    Debug.Print Evaluate("IFERROR(IF(Hit(0),Hit(9),Hit(9)),Hit(1))"), history
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, [
            "2\t12", "3\t12203", "15\t12203456", "False\t122034567",
            "True\t1220345678", "1\t122034567801",
        ]);
    }

    #[test]
    fn vba_evaluate_selectors_and_error_fallbacks_do_not_run_unused_project_code() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Private history As String
Function Mark(ByVal n As Long)
    history = history & CStr(n)
    If n = 0 Then
        Mark = CVErr(2042)
    Else
        Mark = n
    End If
End Function
Sub Probe()
    Range("A1").Value2 = CVErr(2042)
    Debug.Print Evaluate("IFERROR(1/0,Mark(1)+2)"), history
    Debug.Print Evaluate("IFERROR(42,Mark(9))"), history
    Debug.Print IsError(Evaluate("IFNA(1/0,Mark(9))")), history
    Debug.Print Evaluate("IFNA(NA(),Mark(2))"), history
    Debug.Print Evaluate("IFNA(A1,Mark(3))"), history
    Debug.Print Evaluate("IFNA(Mark(0),11)"), history
    Debug.Print Evaluate("IFERROR(Mark(4),1/0)"), history
    Debug.Print Evaluate("IF(Mark(5)>1,10,1/0)"), history
    Debug.Print Evaluate("CHOOSE(Mark(2),11,22)"), history
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(run.immediate_output, [
            "3\t1", "42\t1", "True\t1", "2\t12", "3\t123", "11\t1230",
            "4\t12304", "10\t123045", "22\t1230452",
        ]);
    }

    #[test]
    fn vba_evaluate_combines_project_results_with_worksheet_operators_and_cell_errors() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Private history As String
Function Tick(ByVal n As Long) As Long
    history = history & CStr(n)
    Tick = n
End Function
Sub Probe()
    Range("B1").Value2 = 4
    Debug.Print Evaluate("Tick(1)+Tick(2)*Tick(3)"), history
    Debug.Print Evaluate("Tick(B1+Tick(1))^2"), history
    Debug.Print Evaluate("Tick(2)&""x""&Tick(3)"), history
    Debug.Print Evaluate("-Tick(2)+B1"), Evaluate("Tick(3)>=B1")
    Debug.Print IsError(Evaluate("Tick(1)/0")), Evaluate("Tick(4)%*100")
    Debug.Print Evaluate("IF(FALSE,Tick(7)+Tick(8),Tick(9)*2)"), history
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(result.immediate_output, [
            "7\t123", "25\t12315", "2x3\t1231523", "2\tFalse", "True\t4", "18\t123152323149",
        ]);
    }

    #[test]
    fn vba_evaluate_eager_functions_share_range_and_project_arguments() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Private count As Long
Function Seen(ByVal n As Long) As Long
    count = count + 1
    Seen = n
End Function
Sub Probe()
    Range("A1:A2").Value2 = 5
    Debug.Print Evaluate("SUM(A1:A2,Seen(3),ABS(Seen(-2)))"), count
    Debug.Print Evaluate("ROUND(AVERAGE(Seen(1),A1:A2),0)"), count
    Debug.Print Evaluate("LEFT(""abc"",Seen(2))"), count
    Debug.Print Evaluate("IF(FALSE,SUM(Seen(7),Seen(8)),MAX(Seen(9),A1:A2))"), count
End Sub
"#;
        let output = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(output.immediate_output, ["15\t2", "4\t3", "ab\t4", "9\t5"]);
    }

    #[test]
    fn vba_evaluate_reuses_project_values_in_lookups_criteria_and_text_operations() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Private calls As Long
Function KeyOf(ByVal n As Long) As Long
    calls = calls + 1
    KeyOf = n
End Function
Sub Probe()
    Range("A1").Value2 = 1
    Range("A2").Value2 = 2
    Range("B1").Value2 = 20
    Range("B2").Value2 = 40
    Debug.Print Evaluate("VLOOKUP(KeyOf(2),A1:B2,2,FALSE)"), calls
    Debug.Print Evaluate("MATCH(KeyOf(1),A1:A2,0)"), calls
    Debug.Print Evaluate("SUMIF(A1:A2,KeyOf(2),B1:B2)"), calls
    Debug.Print Evaluate("COUNTIF(A1:A2,"">=""&KeyOf(1))"), calls
    Debug.Print Evaluate("MEDIAN(B1:B2,KeyOf(25))"), calls
    Debug.Print Evaluate("LARGE(B1:B2,KeyOf(2))"), calls
    Debug.Print Evaluate("SUBSTITUTE(REPT(""AB"",KeyOf(2)),""B"",""c"")"), calls
    Debug.Print Evaluate("ISNA(MATCH(KeyOf(9),A1:A2,0))"), calls
    Debug.Print Evaluate("IF(TRUE,KeyOf(1),VLOOKUP(KeyOf(2),A1:B2,2,FALSE))"), calls
End Sub
"#;
        let output = run_workbook_macro(&mut document, sheet, source, "Probe", &[]).unwrap();
        assert_eq!(output.immediate_output, [
            "40\t1", "1\t2", "40\t3", "2\t4", "25\t5", "20\t6", "AcAc\t7", "True\t8", "1\t9",
        ]);
    }

    #[test]
    fn vba_evaluate_preserves_module_state_and_rejects_ambiguous_or_private_entries() {
        use super::super::WorkbookMacro;
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub Probe()
    Debug.Print Evaluate("NextCount()"), IsError(Evaluate("Duplicated()"))
    Debug.Print IsError(Evaluate("ModuleOnly()")), IsError(Evaluate("MissingFunction()"))
End Sub
"#;
        let counter = ibis_vba::parse_module(r#"
Public Function NextCount() As Long
    Static n As Long
    n = n + 1
    NextCount = n
End Function
Public Function Duplicated() As Long
    Duplicated = 99
End Function
"#).unwrap();
        let other = ibis_vba::parse_module("Public Function Duplicated() As Long\nDuplicated = 98\nEnd Function").unwrap();
        let private = ibis_vba::parse_module("Option Private Module\nPublic Function ModuleOnly() As Long\nModuleOnly = 97\nEnd Function").unwrap();
        let mut runner = WorkbookMacro::load(source).unwrap();
        runner.attach_standard_modules(
            "Main", source, vec![("Counter", counter), ("Other", other), ("Internal", private)], &[], &[],
        ).unwrap();
        for expected in ["1\tTrue", "2\tTrue"] {
            let run = runner.invoke(&mut document, sheet, "Probe", &[]).unwrap();
            assert_eq!(run.immediate_output, [expected, "True\tTrue"]);
        }
    }

    #[test]
    fn vba_evaluate_brackets_pass_raw_excel_expressions_and_support_assignment() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub Check()
    Dim cells As Range
    [A2] = 11
    Worksheets(1).[B2] = 6
    With Worksheets(1)
        Set cells = .[A2:B2]
        Debug.Print cells.Address, .[SUM(A2:B2)]
    End With
    Debug.Print [A2].Value2, [LEN("]")]
End Sub
"#;
        let run = run_workbook_macro(&mut document, sheet, source, "Check", &[]).unwrap();
        assert_eq!(run.immediate_output, ["$A$2:$B$2	17", "11	1"]);
    }

    #[test]
    fn vba_evaluate_resolves_read_only_workbook_references_and_sheet_context() {
        let temporary = tempfile::tempdir().unwrap();
        let imported_path = temporary.path().join("Linked Data.xlsx");
        let opened = ibis_formats::open(ibis_formats::blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut imported = Document::new(opened.presentation);
        let sheet = imported.presentation().slides[0].id;
        let prepare = r#"
Sub Seed()
    Worksheets(1).Name = "Sales Totals"
    Range("A1:A2").Value2 = 5
    Range("B1").Value2 = 3
    ThisWorkbook.Names.Add Name:="ResultValue", RefersTo:="='Sales Totals'!$B$1"
End Sub
"#;
        run_workbook_macro(&mut imported, sheet, prepare, "Seed", &[]).unwrap();
        let bytes = opened
            .source
            .save(imported.presentation(), Default::default())
            .unwrap();
        std::fs::write(&imported_path, &bytes).unwrap();
        std::fs::write(temporary.path().join("Auxiliary.xlsx"), &bytes).unwrap();

        let mut main = Document::new(blank(Kind::Workbook));
        main.set_file(Some(
            temporary.path().join("Main.xlsm").to_str().unwrap().into(),
        ));
        let sheet = main.presentation().slides[0].id;
        let evaluate = r#"
Option Explicit
Sub Probe()
    Dim other As Workbook, auxiliary As Workbook, area As Range, named As Range
    Set other = Workbooks.Open(Filename:="Linked Data.xlsx", ReadOnly:=True, UpdateLinks:=0)
    Set area = Application.Evaluate("'[Linked Data.xlsx]Sales Totals'!A1:A2")
    Set named = ['[Linked Data.xlsx]Sales Totals'!ResultValue]
    Debug.Print area.Parent.Parent Is other, area.Address, named.Value2
    Range("A1").Value2 = 7
    Debug.Print [SUM('[Linked Data.xlsx]Sales Totals'!A1:A2,A1)]
    ThisWorkbook.Names.Add Name:="ResultValue", RefersTo:="=100"
    Debug.Print [SUM('[Linked Data.xlsx]Sales Totals'!ResultValue,A1)]
    Set area = [INDEX('[Linked Data.xlsx]Sales Totals'!A1:A2,2)]
    Debug.Print area.Parent.Parent Is other, area.Address, area.Value2
    Debug.Print IsError([SUM('/wrong/[Linked Data.xlsx]Sales Totals'!A1:A2)])
    Debug.Print other.Worksheets("Sales Totals").Evaluate("SUM(A1:A2)")
    Set auxiliary = Workbooks.Open(Filename:="Auxiliary.xlsx", ReadOnly:=True)
    Set area = other.Worksheets("Sales Totals").Evaluate("'[Auxiliary.xlsx]Sales Totals'!A1")
    Debug.Print area.Parent.Parent Is auxiliary, area.Value2
    Debug.Print other.Worksheets("Sales Totals").Evaluate("SUM('[Auxiliary.xlsx]Sales Totals'!ResultValue,A1)")
    Set area = other.Worksheets("Sales Totals").Evaluate("A2:B2")
    Debug.Print area.Address, area.Parent.Name
    On Error Resume Next
    area.Value2 = 99
    Debug.Print Err.Number
End Sub
"#;
        let run = run_workbook_macro(&mut main, sheet, evaluate, "Probe", &[]).unwrap();
        assert_eq!(
            run.immediate_output,
            [
                "True\t$A$1:$A$2\t3", "17", "10", "True\t$A$2\t5", "True",
                "10", "True\t5", "8", "$A$2:$B$2\tSales Totals", "1004",
            ]
        );
        assert_eq!(std::fs::read(imported_path).unwrap(), bytes);
    }

    #[test]
    fn vba_evaluate_returns_workbook_values_arrays_and_range_objects() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub CheckEvaluate()
    Dim other As Worksheet, selected As Range, data As Variant
    Set other = Worksheets.Add(After:=Worksheets(1))
    other.Name = "Other sheet"
    Worksheets(1).Range("A1").Value2 = 3
    other.Range("A1").Value2 = 7
    other.Range("B1").Value2 = 8
    ThisWorkbook.Names.Add Name:="Rate", RefersTo:="=0.5"
    ThisWorkbook.Names.Add Name:="NamedCell", RefersTo:="='Other sheet'!$B$1"
    Set selected = Application.Evaluate(Name:="A1, B1")
    Debug.Print selected.Parent.Name, selected.Address, selected.Areas.Count
    Set selected = Worksheets(1).Evaluate("A1")
    Debug.Print selected.Parent.Name, selected.Value2
    Set selected = Evaluate("NamedCell")
    Debug.Print selected.Parent.Name, selected.Value2
    Set selected = Application.Evaluate("A1:B2 B2:C3")
    Debug.Print selected.Address
    Debug.Print Worksheets(1).Evaluate("=A1*Rate + 'Other sheet'!A1")
    Debug.Print Application.Evaluate("SUM(A1:B1)")
    data = Evaluate("{1,2;3,4}")
    Debug.Print UBound(data, 1), UBound(data, 2), data(2, 1)
    Debug.Print CStr(Application.Evaluate("=1/0")), CStr(Evaluate("MissingName"))
    On Error Resume Next
    Debug.Print Evaluate(String$(256, "a"))
    Debug.Print Err.Number
End Sub
"#;
        let result =
            run_workbook_macro(&mut document, sheet, source, "CheckEvaluate", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "Other sheet\t$A$1,$B$1\t2",
                "Sheet1\t3",
                "Other sheet\t8",
                "$B$2",
                "8.5",
                "15",
                "2\t2\t3",
                "Error 2007\tError 2029",
                "1004",
            ]
        );
    }
}
