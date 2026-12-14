// SPDX-License-Identifier: AGPL-3.0-only
// Copyright (c) ibis inc.
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.
//! Review 0.8.5 (再計算の Tarjan 法が再帰): a running-total column of a million rows is one dependency chain a million
//! cells long. The calculation walks it with an explicit stack, so it runs on a thread with the small stack of the web version.
use ibis_calc::eval::Book;
use ibis_calc::recalc::recalculate;
use ibis_calc::CellValue;

const ROWS: u32 = 1_000_000;

/// Column A: A1 is 1; A(n) is `=A(n-1)+1`.
struct Running {
    formulas: Vec<String>,
}

impl Book for Running {
    fn sheet_count(&self) -> usize {
        1
    }
    fn sheet_name(&self, _sheet: usize) -> &str {
        "Sheet1"
    }
    fn value(&self, _sheet: usize, row: u32, column: u32) -> CellValue {
        if (row, column) == (0, 0) { CellValue::Number(1.0) } else { CellValue::Empty }
    }
    fn formula(&self, _sheet: usize, row: u32, column: u32) -> Option<&str> {
        if column == 0 && row >= 1 { self.formulas.get(row as usize - 1).map(|s| s.as_str()) } else { None }
    }
    fn for_each_cell(&self, _s: usize, _a: (u32, u32, u32, u32), _f: &mut dyn FnMut(u32, u32, &CellValue)) {}
    fn extent(&self, _sheet: usize) -> (u32, u32) {
        (ROWS, 1)
    }
    fn defined_name(&self, _name: &str, _sheet: Option<usize>) -> Option<String> {
        None
    }
    fn dynamic(&self, _sheet: usize, _row: u32, _column: u32) -> bool {
        false
    }
}

#[test]
fn a_chain_of_a_million_cells_is_calculated_on_a_small_stack() {
    let handle = std::thread::Builder::new()
        .stack_size(1024 * 1024)
        .spawn(|| {
            let formulas: Vec<String> = (1..ROWS).map(|r| format!("A{r}+1")).collect();
            let book = Running { formulas };
            let cells: Vec<(usize, u32, u32)> = (1..ROWS).map(|r| (0usize, r, 0u32)).collect();
            let t0 = ibis_calc::clock::monotonic_nanos().unwrap();
            let results = recalculate(&book, &cells, &cells);
            let seconds = (ibis_calc::clock::monotonic_nanos().unwrap() - t0) as f64 / 1e9;
            eprintln!("recalculation of a {ROWS}-row running total: {seconds:.2} s");
            let last = results.iter().find(|r| r.cell == (0, ROWS - 1, 0)).expect("the last cell");
            assert_eq!(last.value, CellValue::Number(ROWS as f64));
        })
        .unwrap();
    handle.join().unwrap();
}

#[test]
fn external_formula_cycles_keep_distinct_convergence_groups_across_native_bridges() {
    use ibis_calc::recalc::DependencyIndex;

    // A2 and A3 form one cycle. A4 is independent and references itself.
    // Native A5 connects both to A6, the last external function.
    let book = Running {
        formulas: ["Custom(A3)", "Custom(A2)", "Custom(A4)", "A3+A4", "Custom(A5)"]
            .map(String::from)
            .to_vec(),
    };
    let cells = (1..=5).map(|row| (0, row, 0)).collect::<Vec<_>>();
    let index = DependencyIndex::build(&book, &cells);
    for order in [[4, 2, 1, 0], [0, 1, 2, 4]] {
        let inputs = order.map(|i| cells[i]);
        let schedule = index.external_schedule(&inputs, true).unwrap();
        let at = |row: usize| schedule[order.iter().position(|&i| i == row - 2).unwrap()];
        assert_eq!(at(2), at(3));
        assert!(at(2).1.is_some() && at(4).1.is_some());
        assert_ne!(at(2).1, at(4).1);
        assert_eq!((at(2).0, at(4).0), (0, 0));
        assert_eq!(at(6), (1, None));
        assert_eq!(index.external_passes(&inputs, true), None);
    }
    assert_eq!(index.external_schedule(&[], true), Some(Vec::new()));
}

#[test]
fn external_schedule_reports_only_native_members_of_the_same_cycle() {
    use ibis_calc::recalc::DependencyIndex;
    let book = Running {
        formulas: ["Custom(A4)", "A2+1", "A3+1", "A4*2", "Custom(A5)"].map(String::from).to_vec(),
    };
    let cells = (1..=5).map(|row| (0, row, 0)).collect::<Vec<_>>();
    let index = DependencyIndex::build(&book, &cells);
    let mut peers = Vec::new();
    let plan = index.external_schedule_with_peers(&[cells[0], cells[4]], true, |cell, level, id| {
        peers.push((cell, level, Some(id)));
    }).unwrap();
    peers.sort();
    let id = plan[0].1;
    assert!(id.is_some());
    assert_eq!(peers, [(cells[1], 0, id), (cells[2], 0, id)]);
    assert_eq!(plan[1], (1, None));
}

#[test]
fn external_array_children_alias_the_anchor_but_never_become_peers() {
    use ibis_calc::recalc::DependencyIndex;

    let book = Running {
        formulas: ["Pair(A3)", "B2+1", "Custom(B2)"].map(String::from).to_vec(),
    };
    let cells = [(0, 1, 0), (0, 2, 0), (0, 3, 0)];
    let inputs = [cells[0], cells[2]];
    let child = (0, 1, 1);
    let index = DependencyIndex::build(&book, &cells);
    let mut peers = Vec::new();
    let plan = index.external_array_schedule(&inputs, true, &[(child, cells[0])], |cell, _, _| {
        peers.push(cell);
    }).unwrap();
    assert!(plan[0].1.is_some());
    assert_eq!(peers, [cells[1]]);
    assert_eq!(plan[1], (1, None));
    for invalid in [
        vec![(child, cells[1])],
        vec![(cells[2], cells[0])],
        vec![(child, cells[0]), (child, cells[2])],
    ] {
        assert!(index.external_array_schedule(&inputs, true, &invalid, |_, _, _| {}).is_none());
    }
}
