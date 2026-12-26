// SPDX-License-Identifier: AGPL-3.0-only
// Copyright (c) ibis inc.
// Additional terms under AGPL-3.0 section 7(b): see NOTICE.

//! Excel Object Model (`Application`, `Workbooks`, `Worksheets`, `Range`, `Font`, `Interior`,
//! `Borders`, `Characters`, `ListObjects`, `ChartObjects`/`Chart`, `PivotTables`, `Shapes`,
//! `PageSetup`, `Names`, `Comments`/`CommentsThreaded`, `WorksheetFunction`, `Evaluate`,
//! `CreateObject`) hosted inside `ibis-vba-runtime` (GitHub issue #252 Phase 2).

use std::cmp::Ordering;
use std::collections::HashSet;
use std::time::SystemTime;

use ibis_calc::formula::{self, Axis};
use ibis_calc::input::{Typed, parse_imported};
use ibis_vba::{Debugger, Host, HostError, ObjectHandle, SequentialInput, Value, VbaArray};
use ibis_vba_abi::IbisVbaHostVtable;

use crate::array_list::ArrayLists;
use crate::excel_calc::{
    calc_result_to_vba, calc_to_json, eval_formula_in_workbook, find_cell_mut, format_a1,
    format_vba_arg_as_formula, get_or_insert_cell_mut, json_to_vba, parse_a1_range,
    recalculate_workbook, vba_to_json,
};
use crate::msxml::MsxmlObjects;
use crate::native_declare;
use crate::protocol::{
    CellSnapshot, CellValJson, ChartSnapshot, DefinedNameSnapshot, HostMutation, SandboxConfig,
    ShapeSnapshot, SheetSnapshot, TableSnapshot, WorkbookSnapshot,
};
use crate::sandbox::{self, SandboxObjects};
use crate::vbe_debugger::ChannelDebugger;

#[path = "cube.rs"]
mod cube;

#[path = "range_find.rs"]
mod search;

#[path = "range_address.rs"]
mod address;
#[path = "range_areas.rs"]
mod areas;
#[path = "pivot_ranges.rs"]
mod pivot_ranges;

const MAX_HOST_OBJECTS: usize = 32_768;

/// Excel object model handle kinds allocated inside [`ExcelHost`].
#[derive(Clone, Debug)]
enum Obj {
    Application,
    Workbooks,
    Workbook(usize),
    Queries,
    Query(usize),
    /// `Worksheets`, or with `all` `Sheets` (the chart sheets too).
    Worksheets { wb: usize, all: bool },
    Worksheet { wb: usize, sheet: usize },
    Multi { wb:usize, sheet:usize, parts:std::sync::Arc<[RangeRect]>, collection:bool },
    Range { wb: usize, sheet: usize, r1: u32, c1: u32, r2: u32, c2: u32 },
    Font { wb: usize, sheet: usize, r1: u32, c1: u32, r2: u32, c2: u32 },
    Interior { wb: usize, sheet: usize, r1: u32, c1: u32, r2: u32, c2: u32 },
    Borders { wb: usize, sheet: usize, r1: u32, c1: u32, r2: u32, c2: u32 },
    Characters { wb: usize, sheet: usize, row: u32, col: u32, start: usize, len: Option<usize> },
    ListObjects { wb: usize, sheet: usize },
    ListObject { wb: usize, sheet: usize, index: usize },
    ChartObjects { wb: usize, sheet: usize },
    ChartObject { wb: usize, sheet: usize, index: usize },
    Chart { wb: usize, sheet: usize, index: usize },
    ChartTitle { wb: usize, sheet: usize, index: usize },
    PivotTables { wb: usize, sheet: usize },
    PivotTable { wb: usize, sheet: usize, index: usize },
    PivotCache { wb: usize, sheet: usize, index: usize },
    CubeFields { wb: usize, sheet: usize, index: usize },
    CubeField { wb: usize, sheet: usize, index: usize, field: usize },
    Shapes { wb: usize, sheet: usize },
    Shape { wb: usize, sheet: usize, index: usize },
    TextFrame { wb: usize, sheet: usize, index: usize },
    ShapeCharacters { wb: usize, sheet: usize, index: usize },
    PageSetup { wb: usize, sheet: usize },
    Names { wb: usize, sheet: Option<usize> },
    Name { wb: usize, index: usize },
    Comment { wb: usize, sheet: usize, row: u32, col: u32, threaded: bool },
    WorksheetFunction,
    /// What the macro has deleted, or what was on a sheet it deleted.
    Deleted,
}

impl Obj {
    /// The place of the sheet it is on, with its workbook.
    fn sheet_mut(&mut self) -> Option<(usize, &mut usize)> {
        match self {
            Obj::Worksheet { wb, sheet }
            | Obj::Multi { wb,sheet,.. }
            | Obj::Range { wb, sheet, .. }
            | Obj::Font { wb, sheet, .. }
            | Obj::Interior { wb, sheet, .. }
            | Obj::Borders { wb, sheet, .. }
            | Obj::Characters { wb, sheet, .. }
            | Obj::ListObjects { wb, sheet }
            | Obj::ListObject { wb, sheet, .. }
            | Obj::ChartObjects { wb, sheet }
            | Obj::ChartObject { wb, sheet, .. }
            | Obj::Chart { wb, sheet, .. }
            | Obj::ChartTitle { wb, sheet, .. }
            | Obj::PivotTables { wb, sheet }
            | Obj::PivotCache { wb, sheet, .. }
            | Obj::CubeFields { wb, sheet, .. }
            | Obj::CubeField { wb, sheet, .. }
            | Obj::PivotTable { wb, sheet, .. }
            | Obj::Shapes { wb, sheet }
            | Obj::Shape { wb, sheet, .. }
            | Obj::TextFrame { wb, sheet, .. }
            | Obj::ShapeCharacters { wb, sheet, .. }
            | Obj::PageSetup { wb, sheet }
            | Obj::Names { wb, sheet: Some(sheet) }
            | Obj::Comment { wb, sheet, .. } => Some((*wb, sheet)),
            Obj::Application
            | Obj::Queries | Obj::Query(_)
            | Obj::Workbooks
            | Obj::Workbook(_)
            | Obj::Worksheets { .. }
            | Obj::Names { sheet: None, .. }
            | Obj::Name { .. }
            | Obj::WorksheetFunction
            | Obj::Deleted => None,
        }
    }

    /// Follow `count` rows or columns put in before `at` of the sheet it is on (`count` < 0: taken out from `at`), as a reference to the cells does. False
    /// when none of its cells is left.
    fn move_cells(&mut self, axis: Axis, at: u32, count: i64) -> bool {
        if let Obj::Multi { wb, sheet, parts, .. } = self {
            let kept:Vec<_> = parts.iter().filter_map(|a|{
                let mut single=Obj::Range{wb:*wb,sheet:*sheet,r1:a.r1,c1:a.c1,r2:a.r2,c2:a.c2};
                if !single.move_cells(axis,at,count){return None}
                let Obj::Range{wb,sheet,r1,c1,r2,c2}=single else{unreachable!()};
                Some(RangeRect{wb,sheet,r1,c1,r2,c2})
            }).collect();
            *parts=kept.into();
            return !parts.is_empty();
        }
        let (top, left, bottom, right) = match self {
            Obj::Range { r1, c1, r2, c2, .. } | Obj::Font { r1, c1, r2, c2, .. } | Obj::Interior { r1, c1, r2, c2, .. } | Obj::Borders { r1, c1, r2, c2, .. } => (r1, c1, Some(r2), Some(c2)),
            Obj::Characters { row, col, .. } | Obj::Comment { row, col, .. } => (row, col, None, None),
            _ => return true,
        };
        let corner = |row: u32, column: u32| formula::Corner { row, column, row_fixed: false, column_fixed: false };
        let end = corner(bottom.as_deref().map_or(*top, |r| *r), right.as_deref().map_or(*left, |c| *c));
        let area = formula::AreaRef { sheet: None, start: corner(*top, *left), end, whole_columns: false, whole_rows: false };
        let Some(moved) = formula::adjust_area(&area, "", "", axis, at, count) else { return false };
        (*top, *left) = (moved.start.row, moved.start.column);
        if let (Some(bottom), Some(right)) = (bottom, right) {
            (*bottom, *right) = (moved.end.row, moved.end.column);
        }
        true
    }

    /// What a macro asks of it (`name`; `set`: a property is given a value) that the editor has no command for: the change would be lost (#252).
    fn not_applied(&self, name: &str, set: bool, arguments: bool) -> Option<&'static str> {
        Some(match (self, name) {
            (Obj::ListObject { .. }, _) if set => "Changing a table",
            (Obj::Shape { .. } | Obj::ShapeCharacters { .. }, _) if set => "Changing a shape",
            (Obj::PageSetup { .. }, _) if set => "Changing PageSetup",
            _ if set => return None,
            (Obj::ListObjects { .. }, "add") => "ListObjects.Add",
            (Obj::Shapes { .. }, "addshape" | "addtextbox") => "Adding a shape",
            (Obj::Shape { .. }, "delete") => "Shape.Delete",
            (Obj::Range { .. }, "addcommentthreaded") => "Range.AddCommentThreaded",
            (Obj::Comment { threaded: true, .. }, "delete") => "Deleting a threaded comment",
            (Obj::Comment { threaded: true, .. }, "text") if arguments => "Changing a threaded comment",
            _ => return None,
        })
    }
}

#[derive(Clone, Copy, Debug)]
struct RangeRect {
    wb: usize,
    sheet: usize,
    r1: u32,
    c1: u32,
    r2: u32,
    c2: u32,
}

#[derive(Clone, Debug)]
struct ClipboardRect {
    /// The first cell copied: a formula's references move by the distance from it.
    from: (u32, u32),
    rows: u32,
    cols: u32,
    cells: Vec<CellSnapshot>,
}

/// Complete Excel VBA host state for a single macro execution.
pub(crate) struct ExcelHost {
    pub(crate) workbooks: Vec<WorkbookSnapshot>,
    pub(crate) active_wb: usize,
    pub(crate) sandbox_config: SandboxConfig,
    pub(crate) host_vtable: IbisVbaHostVtable,
    pub(crate) mutations: Vec<HostMutation>,
    pub(crate) sandbox_objects: SandboxObjects,
    array_lists: ArrayLists,
    msxml_objects: MsxmlObjects,
    pub(crate) debugger: Option<ChannelDebugger>,
    objects: Vec<Obj>,
    clipboard: Option<ClipboardRect>,
    search: Option<search::Search>,
    screen_updating: bool,
    display_alerts: bool,
    enable_events: bool,
    calculation: i32,
    status_bar: String,
    /// The books closed by `Workbook.Close` (their places stay, so handles to the other books keep their indices; #252).
    closed: HashSet<usize>,
}

/// Where `Names.Add` has its parameter `RefersToR1C1`.
const NAMES_ADD_R1C1: usize = 9;

/// The `RefersToR1C1` of a name as `RefersTo` is kept (seen from A1).
fn name_from_r1c1(given: &str) -> Result<String, HostError> {
    let formula = ibis_calc::formula::name_from_r1c1(given.strip_prefix('=').unwrap_or(given));
    formula.map(|f| format!("={f}")).ok_or_else(|| HostError::new(1004, format!("RefersToR1C1 is not a formula of single cells and their ranges: '{given}'")))
}

impl ExcelHost {
    pub(crate) fn new(
        mut workbook: WorkbookSnapshot,
        sandbox_config: SandboxConfig,
        host_vtable: IbisVbaHostVtable,
    ) -> Self {
        if workbook.sheets.is_empty() {
            workbook.sheets.push(SheetSnapshot {
                name: "Sheet1".to_owned(),
                code_name: "Sheet1".to_owned(),
                ..SheetSnapshot::shown()
            });
        }
        if workbook.active_sheet >= workbook.sheets.len() {
            workbook.active_sheet = 0;
        }
        if workbook.read_only {
            // Mirror workbook read-only flag into sandbox config too.
        }
        let mut sb = sandbox_config;
        if sb.workbook_path.is_none() {
            sb.workbook_path = workbook.path.clone();
        }
        if workbook.read_only {
            sb.read_only = true;
        }
        Self {
            workbooks: vec![workbook],
            active_wb: 0,
            sandbox_config: sb,
            host_vtable,
            mutations: Vec::new(),
            sandbox_objects: SandboxObjects::default(),
            array_lists: ArrayLists::default(),
            msxml_objects: MsxmlObjects::default(),
            debugger: None,
            objects: Vec::new(),
            clipboard: None,
            search: None,
            screen_updating: true,
            display_alerts: true,
            enable_events: true,
            calculation: -4105, // xlCalculationAutomatic
            status_bar: String::new(),
            closed: HashSet::new(),
        }
    }

    fn alloc(&mut self, obj: Obj) -> Result<Value, HostError> {
        if self.objects.len() >= MAX_HOST_OBJECTS {
            return Err(HostError::new(28, "VBA host object limit exceeded"));
        }
        let handle = ObjectHandle((self.objects.len() + 1) as u64);
        self.objects.push(obj);
        Ok(Value::Object(handle))
    }

    fn cube_fields(&self, wb: usize, sheet: usize, index: usize) -> Result<&[crate::protocol::CubeFieldSnapshot], HostError> {
        self.workbooks[wb].sheets[sheet].pivots.get(index).and_then(|p| p.cube_fields.as_deref())
            .ok_or_else(|| HostError::new(1004, "Expected an OLAP PivotTable"))
    }

    fn get_obj(&self, handle: ObjectHandle) -> Option<Obj> {
        let idx = usize::try_from(handle.0.checked_sub(1)?).ok()?;
        self.objects.get(idx).cloned()
    }

    /// The object a call is on, refused when its sheet was deleted or not read, or when the editor could not apply the change (#252).
    fn check_call(&self, obj: &Obj, name: &str, set: bool, arguments: bool) -> Result<(), HostError> {
        if matches!(obj, Obj::Deleted) {
            return Err(HostError::new(424, "Object required: it was deleted"));
        }
        let Some((wb, &mut sheet)) = obj.clone().sheet_mut() else { return Ok(()) };
        let book = &self.workbooks[wb];
        let known = !set && matches!(obj, Obj::Worksheet { .. }) && matches!(name, "name" | "index" | "visible" | "codename");
        if let Some(s) = book.sheets.get(sheet).filter(|s| s.unread && !known) {
            return Err(HostError::new(1004, format!("The contents of the sheet '{}' cannot be read by a macro yet", s.name)));
        }
        match obj.not_applied(name, set, arguments).filter(|_| book.applied_by_editor) {
            Some(what) => Err(HostError::new(1004, format!("{what} is not supported yet by a macro"))),
            None => Ok(()),
        }
    }

    /// Only cell edits that can acquire an internal slide in the atomic batch may target a hidden sheet.
    fn ensure_shown(&self, wb: usize, sheet: usize) -> Result<(), HostError> {
        match self.workbooks.get(wb).filter(|b| b.applied_by_editor).and_then(|b| b.sheets.get(sheet)) {
            Some(s) if s.visible != -1 => Err(HostError::new(1004, format!("The sheet '{}' is hidden: a macro cannot change a hidden sheet yet", s.name))),
            _ => Ok(()),
        }
    }

    /// Take the sheet at `gone` out of the workbook: what the macro holds of the sheets after it follows them, and what it holds of `gone` is an error
    /// to use (#252: it was of the sheet that came into its place). The next shown sheet is active, or the one before.
    fn remove_sheet(&mut self, wb: usize, gone: usize) {
        for obj in &mut self.objects {
            let Some((of, sheet)) = obj.sheet_mut() else { continue };
            if of != wb || *sheet < gone {
                continue;
            }
            if *sheet == gone {
                *obj = Obj::Deleted;
            } else {
                *sheet -= 1;
            }
        }
        let book = &mut self.workbooks[wb];
        book.sheets.remove(gone);
        if book.active_sheet > gone {
            book.active_sheet -= 1;
        } else if book.active_sheet == gone {
            let shown = |i: &usize| book.sheets[*i].visible == -1;
            book.active_sheet = (gone..book.sheets.len()).find(shown).or_else(|| (0..gone).rev().find(shown)).unwrap_or(0);
        }
    }

    /// Put a new sheet at `at` of the workbook, active, and answer its name: what the macro holds of the sheets from there on follows them.
    fn add_sheet(&mut self, wb: usize, at: usize) -> String {
        for obj in &mut self.objects {
            if let Some((of, sheet)) = obj.sheet_mut()
                && of == wb
                && *sheet >= at
            {
                *sheet += 1;
            }
        }
        let book = &mut self.workbooks[wb];
        let mut n = book.sheets.len() + 1;
        while book.sheets.iter().any(|s| s.name.eq_ignore_ascii_case(&format!("Sheet{n}"))) {
            n += 1;
        }
        let name = format!("Sheet{n}");
        // (No code name when another sheet has that one, or when theirs are not known.)
        let taken = book.code_names_unknown || book.sheets.iter().any(|s| s.code_name.eq_ignore_ascii_case(&name));
        let code_name = if taken { String::new() } else { name.clone() };
        book.sheets.insert(at, SheetSnapshot { name: name.clone(), code_name, ..SheetSnapshot::shown() });
        book.active_sheet = at;
        name
    }

    /// The first formula of the cells of a range: what is put back as values there would lose it.
    fn has_formula(&self, wb: usize, sheet: usize, (r1, c1, r2, c2): (u32, u32, u32, u32)) -> bool {
        self.workbooks[wb].sheets[sheet].cells.iter().any(|c| (r1..=r2).contains(&c.row) && (c1..=c2).contains(&c.col) && (c.formula.is_some() || c.formula_hidden))
    }

    /// What the macro holds of the cells, the formulas and the names of the workbook after `count` rows or columns were put in before `at` of `sheet` (`count` < 0: taken out from `at`).
    fn move_references(&mut self, wb: usize, sheet: usize, axis: Axis, at: u32, count: i64) {
        for obj in &mut self.objects {
            if obj.sheet_mut().is_some_and(|(of, on)| (of, *on) == (wb, sheet)) && !obj.move_cells(axis, at, count) {
                *obj = Obj::Deleted;
            }
        }
        let target = self.sheet_name(wb, sheet);
        let book = &mut self.workbooks[wb];
        let names: Vec<String> = book.sheets.iter().map(|s| s.name.clone()).collect();
        let body = |f: &str| f.strip_prefix('=').unwrap_or(f).to_owned();
        for s in &mut book.sheets {
            for f in s.cells.iter_mut().filter_map(|c| c.formula.as_mut()) {
                *f = format!("={}", formula::adjust_references_in(&body(f), &names, &s.name, &target, axis, at, count));
            }
        }
        for n in &mut book.defined_names {
            let own = n.scope_sheet.clone().unwrap_or_default();
            n.refers_to = format!("={}", formula::adjust_name_references_in(&body(&n.refers_to), &names, &own, &target, axis, at, count));
        }
    }

    fn record(&mut self, wb: usize, mutation: HostMutation) {
        if wb == 0 {
            self.mutations.push(mutation);
        }
    }

    fn ensure_writable(
        &self,
        wb: usize,
        sheet: usize,
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
    ) -> Result<(), HostError> {
        self.ensure_shown(wb, sheet)?;
        if self.workbooks[wb].sheets[sheet]
            .cells
            .iter()
            .filter_map(|cell| cell.array_bounds)
            .any(|(a, b, c, d)| {
                a <= r2
                    && b <= c2
                    && c >= r1
                    && d >= c1
                    && !(r1 <= a && c1 <= b && r2 >= c && c2 >= d)
            })
        {
            return Err(HostError::new(1004, "Cannot change part of an array"));
        }
        let book = self
            .workbooks
            .get(wb)
            .ok_or_else(|| HostError::new(9, "Workbook index out of range"))?;
        if book.read_only {
            return Err(HostError::new(
                1004,
                "Cannot modify cells in a read-only workbook",
            ));
        }
        let sh = book
            .sheets
            .get(sheet)
            .ok_or_else(|| HostError::new(9, "Worksheet index out of range"))?;
        if sh.protected {
            // Check every cell in the target range; cells default to `locked = true`.
            for r in r1..=r2 {
                for c in c1..=c2 {
                    let locked = sh
                        .cells
                        .iter()
                        .find(|cell| cell.row == r && cell.col == c)
                        .is_none_or(|cell| cell.locked);
                    if locked {
                        return Err(HostError::new(
                            1004,
                            "The cell or chart you're trying to change is on a protected sheet",
                        ));
                    }
                }
            }
        }
        Ok(())
    }

    fn ensure_sheet_structure_writable(&self, wb: usize, sheet: usize) -> Result<(), HostError> {
        self.ensure_shown(wb, sheet)?;
        let book = self
            .workbooks
            .get(wb)
            .ok_or_else(|| HostError::new(9, "Workbook index out of range"))?;
        if book.read_only {
            return Err(HostError::new(
                1004,
                "Cannot modify a read-only workbook",
            ));
        }
        if book.sheets.get(sheet).is_some_and(|s| s.protected) {
            return Err(HostError::new(
                1004,
                "Cannot modify protected worksheet structure",
            ));
        }
        Ok(())
    }

    fn sheet_name(&self, wb: usize, sheet: usize) -> String {
        self.workbooks
            .get(wb)
            .and_then(|b| b.sheets.get(sheet))
            .map(|s| s.name.clone())
            .unwrap_or_default()
    }

    fn resolve_sheet_index(&self, wb: usize, all: bool, arg: &Value) -> Result<usize, HostError> {
        let book = self
            .workbooks
            .get(wb)
            .ok_or_else(|| HostError::new(9, "Subscript out of range"))?;
        // Worksheets counts the hidden ones and not the chart sheets, as in Excel.
        let mut places = (0..book.sheets.len()).filter(|&i| all || !book.sheets[i].other);
        match arg {
            Value::Text(name) => places
                .find(|&i| book.sheets[i].name.eq_ignore_ascii_case(name))
                .ok_or_else(|| HostError::new(9, format!("Worksheet '{name}' not found"))),
            _ => {
                let i = value_to_i32(arg)?;
                let nth = usize::try_from(i).ok().and_then(|i| i.checked_sub(1));
                nth.and_then(|n| places.nth(n)).ok_or_else(|| HostError::new(9, "Worksheet index out of range"))
            }
        }
    }

    fn resolve_range(
        &mut self,
        wb: usize,
        default_sheet: usize,
        anchor: Option<(u32, u32)>,
        args: &[Value],
    ) -> Result<Value, HostError> {
        match args {
            [first] => {
                if let Value::Object(h) = first
                    && let Some(Obj::Range { wb: rwb, sheet, r1, c1, r2, c2 }) = self.get_obj(*h) {
                        return self.alloc(Obj::Range { wb: rwb, sheet, r1, c1, r2, c2 });
                    }
                let text = first.text();
                let trimmed = text.trim();
                if trimmed.contains(',') && !trimmed.contains(['!',char::from(39)]) {
                    let mut ranges=Vec::new();
                    for piece in trimmed.split(','){
                        if ranges.len()>=256 || parse_a1_range(piece.trim()).is_none(){return Err(HostError::new(1004,"Invalid range list"))}
                        ranges.push(self.resolve_range(wb,default_sheet,anchor,&[Value::Text(piece.trim().into())])?);
                    }
                    return self.combine(&ranges,false);
                }
                // Check defined names first if not a direct A1 range.
                if let Some(parsed) = parse_a1_range(trimmed) {
                    let sheet = if let Some(ref sname) = parsed.sheet_name {
                        self.workbooks[wb]
                            .sheets
                            .iter()
                            .position(|s| s.name.eq_ignore_ascii_case(sname))
                            .ok_or_else(|| HostError::new(9, format!("Unknown sheet '{sname}'")))?
                    } else {
                        default_sheet
                    };
                    let (ar, ac) = anchor.unwrap_or((0, 0));
                    let r1 = ar.saturating_add(parsed.r1);
                    let c1 = ac.saturating_add(parsed.c1);
                    let mut r2 = ar.saturating_add(parsed.r2);
                    let mut c2 = ac.saturating_add(parsed.c2);
                    if parsed.spill
                        && let Some(cell) = self.workbooks[wb].sheets[sheet]
                            .cells
                            .iter()
                            .find(|c| c.row == r1 && c.col == c1)
                            && let Some((sr, sc)) = cell.spill_size {
                                r2 = r1 + sr.saturating_sub(1);
                                c2 = c1 + sc.saturating_sub(1);
                            }
                    return self.alloc(Obj::Range { wb, sheet, r1, c1, r2, c2 });
                }
                // Try resolving a workbook/sheet defined name.
                if let Some(dn) = self.find_defined_name(wb, default_sheet, trimmed)
                    && let Some(parsed) = parse_a1_range(&dn.refers_to) {
                        let sheet = if let Some(ref sname) = parsed.sheet_name {
                            self.workbooks[wb]
                                .sheets
                                .iter()
                                .position(|s| s.name.eq_ignore_ascii_case(sname))
                                // (Its sheet was deleted, or is another file's: not the same cells of the active sheet.)
                                .ok_or_else(|| HostError::new(1004, format!("The name '{trimmed}' refers to a sheet that is not in the workbook")))?
                        } else {
                            default_sheet
                        };
                        return self.alloc(Obj::Range {
                            wb,
                            sheet,
                            r1: parsed.r1,
                            c1: parsed.c1,
                            r2: parsed.r2,
                            c2: parsed.c2,
                        });
                    }
                Err(HostError::new(1004, format!("Invalid range reference '{trimmed}'")))
            }
            [first, second] => {
                let a = self.extract_range_coords(wb, default_sheet, anchor, first)?;
                let b = self.extract_range_coords(wb, default_sheet, anchor, second)?;
                if a.0 != b.0 {
                    return Err(HostError::new(1004, "The two cells of a Range are on different sheets"));
                }
                let r1 = a.1.min(b.1);
                let c1 = a.2.min(b.2);
                let r2 = a.3.max(b.3);
                let c2 = a.4.max(b.4);
                self.alloc(Obj::Range {
                    wb,
                    sheet: a.0,
                    r1,
                    c1,
                    r2,
                    c2,
                })
            }
            _ => Err(HostError::new(450, "Range expects 1 or 2 arguments")),
        }
    }

    fn extract_range_coords(
        &self,
        wb: usize,
        default_sheet: usize,
        anchor: Option<(u32, u32)>,
        arg: &Value,
    ) -> Result<(usize, u32, u32, u32, u32), HostError> {
        if let Value::Object(h) = arg
            && let Some(Obj::Range { wb: of, sheet, r1, c1, r2, c2 }) = self.get_obj(*h) {
                if of != wb {
                    return Err(HostError::new(1004, "A range of another workbook is not supported here yet"));
                }
                return Ok((sheet, r1, c1, r2, c2));
            }
        let text = arg.text();
        let parsed = parse_a1_range(&text)
            .ok_or_else(|| HostError::new(1004, format!("Invalid range corner '{text}'")))?;
        let sheet = if let Some(ref sname) = parsed.sheet_name {
            self.workbooks[wb]
                .sheets
                .iter()
                .position(|s| s.name.eq_ignore_ascii_case(sname))
                .ok_or_else(|| HostError::new(9, format!("Unknown sheet '{sname}'")))?
        } else {
            default_sheet
        };
        let (ar, ac) = anchor.unwrap_or((0, 0));
        Ok((
            sheet,
            ar.saturating_add(parsed.r1),
            ac.saturating_add(parsed.c1),
            ar.saturating_add(parsed.r2),
            ac.saturating_add(parsed.c2),
        ))
    }

    fn resolve_cells(
        &mut self,
        wb: usize,
        sheet: usize,
        origin: (u32, u32),
        parent_cols: Option<u32>,
        args: &[Value],
    ) -> Result<Value, HostError> {
        match args {
            [] => self.alloc(Obj::Range {
                wb,
                sheet,
                r1: origin.0,
                c1: origin.1,
                r2: 1_048_575,
                c2: 16_383,
            }),
            [idx_val] => {
                let idx = value_to_i32(idx_val)?;
                if idx < 1 {
                    return Err(HostError::new(1004, "Cells index must be >= 1"));
                }
                let cols = parent_cols.unwrap_or(16_384).max(1);
                let z = (idx - 1) as u32;
                let r = origin.0 + z / cols;
                let c = origin.1 + z % cols;
                self.alloc(Obj::Range { wb, sheet, r1: r, c1: c, r2: r, c2: c })
            }
            [row_val, col_val] => {
                let r = value_to_i32(row_val)?;
                if r < 1 {
                    return Err(HostError::new(1004, "Cells row must be >= 1"));
                }
                let c = match col_val {
                    Value::Text(letters) => crate::excel_calc::parse_col_letters(letters.trim())
                        .ok_or_else(|| HostError::new(1004, format!("Invalid column '{letters}'")))?,
                    _ => {
                        let ci = value_to_i32(col_val)?;
                        if ci < 1 {
                            return Err(HostError::new(1004, "Cells column must be >= 1"));
                        }
                        (ci - 1) as u32
                    }
                };
                let rr = origin.0 + (r - 1) as u32;
                let cc = origin.1 + c;
                self.alloc(Obj::Range { wb, sheet, r1: rr, c1: cc, r2: rr, c2: cc })
            }
            _ => Err(HostError::new(450, "Cells expects 0, 1, or 2 arguments")),
        }
    }

    fn find_defined_name(
        &self,
        wb: usize,
        sheet: usize,
        name: &str,
    ) -> Option<DefinedNameSnapshot> {
        let book = self.workbooks.get(wb)?;
        let sh_name = book.sheets.get(sheet).map(|s| s.name.as_str()).unwrap_or("");
        book.defined_names
            .iter()
            .find(|d| {
                d.name.eq_ignore_ascii_case(name)
                    && d.scope_sheet
                        .as_deref()
                        .is_some_and(|s| s.eq_ignore_ascii_case(sh_name))
            })
            .or_else(|| {
                book.defined_names
                    .iter()
                    .find(|d| d.name.eq_ignore_ascii_case(name) && d.scope_sheet.is_none())
            })
            .cloned()
    }

    /// Put `entry` into the workbook's names (in place of the one of its name and scope); its index. `refers_to` is taken as seen from A1, whatever cell is active
    /// (Excel's object model, measured: K0475), which is how a name is kept.
    fn define_name(&mut self, wb: usize, entry: DefinedNameSnapshot) -> usize {
        self.record(
            wb,
            HostMutation::SetDefinedName { name: entry.name.clone(), refers_to: entry.refers_to.clone(), scope_sheet: entry.scope_sheet.clone() },
        );
        let names = &mut self.workbooks[wb].defined_names;
        let index = names.iter().position(|d| d.name.eq_ignore_ascii_case(&entry.name) && d.scope_sheet == entry.scope_sheet);
        let index = index.unwrap_or(names.len());
        if index < names.len() {
            names[index] = entry;
        } else {
            names.push(entry);
        }
        if self.calculation != -4135 {
            recalculate_workbook(&mut self.workbooks[wb], None);
        }
        index
    }

    /// `Names` of the workbook or of a sheet, or the one name `Names(…)` asks for.
    fn names(&mut self, wb: usize, sheet: Option<usize>, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        let names = self.alloc(Obj::Names { wb, sheet })?;
        match (&names, arguments.is_empty()) {
            (Value::Object(handle), false) => self.default_member(*handle, arguments),
            _ => Ok(Some(names)),
        }
    }

    /// `Evaluate`: a name alone is its range, seen from A1; anything else is calculated as in the active cell (Excel, measured: K0475).
    fn evaluate(&mut self, wb: usize, sheet: usize, expression: &str) -> Result<Value, HostError> {
        let body = expression.trim();
        let body = body.strip_prefix('=').unwrap_or(body).trim();
        if let Ok(ibis_calc::formula::Expr::Name { sheet: None, name }) = ibis_calc::formula::parse(body)
            && let Some(defined) = self.find_defined_name(wb, sheet, &name)
        {
            if parse_a1_range(&defined.refers_to).is_some() {
                return self.resolve_range(wb, sheet, None, &[Value::Text(name)]);
            }
            return calc_result_to_vba(&self.workbooks[wb], sheet, 0, 0, body);
        }
        let (row, column, _, _) = self.workbooks[wb].selection;
        calc_result_to_vba(&self.workbooks[wb], sheet, row, column, body)
    }

    /// A defined name as `RefersTo` gives it: what has no `$` is seen from the active cell (Excel, measured: K0475), though it is set as seen from A1.
    fn name_seen(&self, wb: usize, mut name: DefinedNameSnapshot) -> DefinedNameSnapshot {
        let (row, column, _, _) = self.workbooks[wb].selection;
        if let Some(formula) = name.refers_to.strip_prefix('=') {
            name.refers_to = format!("={}", ibis_calc::formula::name_shown_at(formula, (row, column)));
        }
        name
    }

    /// The terms of the system's region the `*Local` properties use (#252 R3).
    fn region(&self) -> crate::local_terms::Region {
        let text = |i: i32| self.system_worksheet_international(i).map(|v| v.text());
        let first = |i: i32, d: char| text(i).and_then(|t| t.chars().next()).unwrap_or(d);
        crate::local_terms::Region {
            list: first(5, ','),
            decimal: first(3, '.'),
            country: self.system_worksheet_international(2).and_then(|v| try_i32(&v)).unwrap_or(1),
        }
    }

    /// The text cell (`row`, `col`) shows (`Range.Text`, #252).
    fn shown_text(&self, wb: usize, sheet: usize, row: u32, col: u32) -> String {
        let book = &self.workbooks[wb];
        let sh = &book.sheets[sheet];
        let Some(cell) = sh.cells.iter().find(|c| c.row == row && c.col == col) else {
            return String::new();
        };
        // A column of no width given is the standard width in the book's standard font (`cell_text::shown`).
        let column_pt = sh.column_widths_pt.get(col as usize).copied().or(sh.default_column_width_pt);
        let font = cell.font_name.as_deref().or(book.standard_font.as_deref()).or(self.workbooks[0].standard_font.as_deref()).unwrap_or("Calibri");
        let size = cell.font_size.or(book.standard_font_size).or(self.workbooks[0].standard_font_size).unwrap_or(11.0);
        crate::cell_text::shown(
            &crate::cell_text::Cell {
                value: &cell.value,
                number_format: cell.number_format.as_deref(),
                font,
                size,
                bold: cell.bold.unwrap_or(false),
                column_pt,
                standard_font: book.standard_font.as_deref().or(self.workbooks[0].standard_font.as_deref()).unwrap_or("Calibri"),
                standard_size: book.standard_font_size.or(self.workbooks[0].standard_font_size).unwrap_or(11.0),
            },
            &self.host_vtable,
        )
    }

    fn get_cell_val(&self, wb: usize, sheet: usize, row: u32, col: u32) -> CellValJson {
        self.workbooks
            .get(wb)
            .and_then(|b| b.sheets.get(sheet))
            .and_then(|s| s.cells.iter().find(|c| c.row == row && c.col == col))
            .map(|c| c.value.clone())
            .unwrap_or(CellValJson::Empty)
    }

    fn set_cell_value_internal(
        &mut self,
        wb: usize,
        sheet: usize,
        row: u32,
        col: u32,
        val: CellValJson,
    ) {
        let sname = self.sheet_name(wb, sheet);
        {
            let sh = &mut self.workbooks[wb].sheets[sheet];
            let cell = get_or_insert_cell_mut(sh, row, col);
            cell.value = val.clone();
            cell.formula = None;
            cell.formula_hidden = false;
            cell.array_formula = false;
            cell.array_bounds = None;
            cell.dynamic_array = false;
            cell.spill_size = None;
        }
        self.record(
            wb,
            HostMutation::SetCellValue {
                sheet: sname,
                row,
                col,
                value: val,
            },
        );
    }

    /// A value given to `Range.Value`: a text is read as Excel reads it there (measured, build 20625: a formula, a number, a date ... in the terms of
    /// US English whatever the system's region; a word led by a sign is text), and stays text in a cell of the text format or after an apostrophe. A
    /// cell of General takes the number format the text or the date brings. A formula given to a range is written for its first cell, `from` cells away.
    fn enter_value(&mut self, wb: usize, sheet: usize, (row, col): (u32, u32), from: (u32, u32), value: &Value) -> Result<(), HostError> {
        let format = self.workbooks[wb].sheets[sheet].cells.iter().find(|c| c.row == row && c.col == col).and_then(|c| c.number_format.clone());
        let format = format.unwrap_or_else(|| "General".to_owned());
        let (entered, brought) = match value {
            Value::Text(t) if t.is_empty() => (CellValJson::Empty, None),
            Value::Text(t) if format == "@" => (CellValJson::Text(t.strip_prefix('\'').unwrap_or(t).to_owned()), None),
            Value::Text(t) => {
                let us = ibis_calc::region::Region::named("en-US").unwrap_or_else(ibis_calc::region::Region::legacy);
                match ibis_calc::region::with_region(us, || parse_imported(t, false)) {
                    Typed::Formula(f) => {
                        formula::parse(&f).map_err(|e| HostError::new(1004, format!("The formula '={f}' cannot be read: {e}")))?;
                        let own = format!("={}", formula::shift(&f, i64::from(from.0), i64::from(from.1)));
                        self.set_cell_formula_internal(wb, sheet, row, col, &own, false);
                        return Ok(());
                    }
                    Typed::Value(v, brought) => (calc_to_json(&v), brought),
                }
            }
            Value::Date(d) if d.fract() == 0.0 => (vba_to_json(value), Some("yyyy/m/d")),
            Value::Date(d) if (0.0..1.0).contains(d) => (vba_to_json(value), Some("h:mm:ss AM/PM")),
            Value::Date(_) => (vba_to_json(value), Some("yyyy/m/d h:mm")),
            _ => (vba_to_json(value), None),
        };
        self.set_cell_value_internal(wb, sheet, row, col, entered);
        if let Some(brought) = brought.filter(|_| format.eq_ignore_ascii_case("general")) {
            self.set_number_format(wb, sheet, row, col, brought);
        }
        Ok(())
    }

    fn set_number_format(&mut self, wb: usize, sheet: usize, row: u32, col: u32, format: &str) {
        let sname = self.sheet_name(wb, sheet);
        get_or_insert_cell_mut(&mut self.workbooks[wb].sheets[sheet], row, col).number_format = Some(format.to_owned());
        self.record(
            wb,
            HostMutation::SetCellStyle {
                sheet: sname,
                row,
                col,
                bold: None,
                italic: None,
                font_name: None,
                font_size: None,
                font_color: None,
                fill_color: None,
                number_format: Some(format.to_owned()),
                border_style: None,
            },
        );
    }

    fn set_cell_formula_internal(
        &mut self,
        wb: usize,
        sheet: usize,
        row: u32,
        col: u32,
        raw: &str,
        dynamic: bool,
    ) {
        self.store_formula(wb, sheet, row, col, raw, dynamic);
        self.recalculate_after_batch(wb);
    }

    fn recalculate_after_batch(&mut self, wb: usize) {
        if self.calculation != -4135 {
            recalculate_workbook(&mut self.workbooks[wb], None);
        }
    }

    fn store_formula(&mut self, wb: usize, sheet: usize, row: u32, col: u32, raw: &str, dynamic: bool) {
        let sname = self.sheet_name(wb, sheet);
        if let Some(stripped) = raw.trim().strip_prefix('=') {
            let formula = format!("={stripped}");
            {
                let sh = &mut self.workbooks[wb].sheets[sheet];
                let cell = get_or_insert_cell_mut(sh, row, col);
                cell.formula = Some(formula.clone());
                cell.formula_hidden = false;
                cell.dynamic_array = dynamic;
                cell.array_formula = false;
                cell.array_bounds = None;
            }
            self.record(
                wb,
                HostMutation::SetCellFormula {
                    sheet: sname,
                    row,
                    col,
                    formula,
                    array_range: None,
                    dynamic_array: dynamic,
                },
            );
        } else {
            // Non-formula string assigned to `.Formula` stores as literal value (Excel parity!).
            let val = if raw.is_empty() {
                CellValJson::Empty
            } else if let Ok(num) = raw.trim().parse::<f64>() {
                CellValJson::Number(num)
            } else if raw.eq_ignore_ascii_case("true") {
                CellValJson::Bool(true)
            } else if raw.eq_ignore_ascii_case("false") {
                CellValJson::Bool(false)
            } else {
                CellValJson::Text(raw.to_owned())
            };
            self.set_cell_value_internal(wb, sheet, row, col, val);
        }
    }

    fn create_object(&mut self, args: &[Value]) -> Result<Value, HostError> {
        let [prog_id_val, ..] = args else {
            return Err(HostError::new(450, "CreateObject requires a ProgID"));
        };
        let prog_id = prog_id_val.text();
        let lower = prog_id.trim().to_ascii_lowercase();
        match lower.as_str() {
            "scripting.filesystemobject" => Ok(self.sandbox_objects.create_fso()),
            "system.collections.arraylist" => self.array_lists.create(),
            "adodb.command" => self.sandbox_objects.create_command(),
            "adodb.connection" => self.sandbox_objects.create_adodb_connection(),
            "adodb.recordset" => self.sandbox_objects.create_adodb_recordset(),
            "msxml2.domdocument.6.0" => self.msxml_objects.create_dom_document(),
            "msxml2.mxnamespacemanager.6.0" => self.msxml_objects.create_namespace_manager(),
            // Explicitly reject dangerous COM / network / shell / CLR ProgIDs (T22, T25).
            _ => Err(HostError::new(
                429,
                format!("ActiveX component can't create object '{prog_id}'"),
            )),
        }
    }

    fn eval_worksheet_function(&self, name: &str, args: &[Value]) -> Result<Value, HostError> {
        // Never allow network-fetching worksheet functions in VBA (T25).
        if name.eq_ignore_ascii_case("webservice") {
            return Err(HostError::new(
                70,
                "Permission denied: WorksheetFunction.WebService is blocked (zero network policy)",
            ));
        }
        let wb = &self.workbooks[self.active_wb];
        let range_fmt = |h: ObjectHandle| -> Option<String> {
            match self.get_obj(h)? {
                Obj::Range { sheet, r1, c1, r2, c2, .. } => {
                    let sh_name = wb.sheets.get(sheet)?.name.as_str();
                    let quoted = if sh_name.contains([' ', '!', '\'']) {
                        format!("'{}'", sh_name.replace('\'', "''"))
                    } else {
                        sh_name.to_owned()
                    };
                    if r1 == r2 && c1 == c2 {
                        Some(format!("{quoted}!{}", format_a1(r1, c1, false, false)))
                    } else {
                        Some(format!(
                            "{quoted}!{}:{}",
                            format_a1(r1, c1, false, false),
                            format_a1(r2, c2, false, false)
                        ))
                    }
                }
                _ => None,
            }
        };
        // Convert VBA underscore names like `StDev_S` -> `STDEV.S`, `Rank_Eq` -> `RANK.EQ`.
        let excel_fn = normalize_wsf_name(name);
        // limit-ok: VBA argument count is bounded by call arity
        let mut arg_parts = Vec::with_capacity(args.len());
        for a in args {
            arg_parts.push(format_vba_arg_as_formula(a, &range_fmt)?);
        }
        let formula = format!("{excel_fn}({})", arg_parts.join(","));
        let res = calc_result_to_vba(wb, wb.active_sheet, 0, 0, &formula)?;
        if let Value::Error(code) = res {
            return Err(HostError::new(
                1004,
                format!("Unable to get the {excel_fn} property of the WorksheetFunction class (error {code})"),
            ));
        }
        Ok(res)
    }

    /// Import text or request a read-only sibling XLSX snapshot. Make it active only after decoding succeeds.
    fn open_file_as_workbook(&mut self, text: bool, args: &[Value]) -> Result<Option<Value>, HostError> {
        use crate::text_open::{Split, TextImport, open_coding, open_text_coding};
        let given = |i: usize| args.get(i).filter(|v| !matches!(v, Value::Missing | Value::Empty));
        let int = |i: usize| -> Result<Option<i32>, HostError> { given(i).map(value_to_i32).transpose() };
        let flag = |i: usize| given(i).is_some_and(value_truthy);
        let one_char = |i: usize| given(i).map(Value::text).and_then(|t| t.chars().next());
        let Some(file) = given(0).map(Value::text) else {
            return Err(HostError::new(450, "Workbooks.Open needs a file name"));
        };
        // Any file, as Excel opens it (12-23 user decision: no sandbox for Workbooks.Open/OpenText; a macro runs only when the user enabled
        // it). A relative name is the workbook's folder's.
        let path = {
            let p = std::path::PathBuf::from(&file);
            match self.sandbox_config.workbook_path.as_deref().map(std::path::Path::new).and_then(std::path::Path::parent) {
                Some(dir) if p.is_relative() => dir.join(p),
                _ => p,
            }
        };
        let extension = path.extension().map(|e| e.to_string_lossy().to_ascii_lowercase()).unwrap_or_default();
        // Only explicit read-only imports of a sibling workbook use the host reader.
        // Keep the wider text-file policy separate and never pass a path to the callback.
        if !text && extension == "xlsx" && flag(2) {
            use std::io::Read;
            if int(1)?.unwrap_or(0) != 0 || (3..args.len()).any(|i| given(i).is_some()) {
                return Err(HostError::new(1004, "Unsupported XLSX open options"));
            }
            let input = sandbox::resolve_sandbox_file(&self.sandbox_config, &file, false)?;
            let failed = || HostError::new(1004, "Cannot decode this read-only XLSX workbook");
            let name = input.file_name().and_then(|n| n.to_str()).ok_or_else(failed)?;
            if self.workbooks.iter().enumerate().any(|(i, b)| !self.closed.contains(&i) && b.name.eq_ignore_ascii_case(name)) {
                return Err(HostError::new(1004, "A workbook with that name is already open"));
            }
            let handle = std::fs::File::open(&input).map_err(|_| HostError::new(1004, "Cannot read this XLSX file"))?;
            let limit = 16 * 1024 * 1024;
            let meta = handle.metadata().map_err(|_| failed())?;
            if !meta.is_file() || meta.len() > limit { return Err(failed()); }
            let mut bytes = Vec::new();
            handle.take(limit + 1).read_to_end(&mut bytes).map_err(|_| failed())?;
            if bytes.len() as u64 > limit { return Err(failed()); }
            let Some((ibis_vba_abi::IBIS_VBA_OK, snapshot)) = self.host_vtable.invoke(ibis_vba_abi::HOST_OP_READ_XLSX, &bytes) else {
                return Err(failed());
            };
            let mut book: WorkbookSnapshot = serde_json::from_slice(&snapshot).map_err(|_| HostError::new(1004, "Invalid workbook snapshot"))?;
            if book.active_sheet >= book.sheets.len() { return Err(failed()); }
            book.read_only = true;
            book.name = name.to_owned();
            book.path = Some(input.to_string_lossy().into_owned());
            let index = self.workbooks.len();
            let result = self.alloc(Obj::Workbook(index))?;
            self.workbooks.push(book);
            self.active_wb = index;
            return Ok(Some(result));
        }
        // Never fall through to the more permissive text reader for other workbook requests.
        let not_text = || HostError::new(1004, format!("Workbooks.Open of '{file}': expected text or a sibling .xlsx with ReadOnly:=True"));
        if self.sandbox_config.book_extensions.contains(&extension) {
            return Err(not_text());
        }
        let csv = self.sandbox_config.comma_extensions.contains(&extension);
        let ansi = self.ansi_code_page();
        let import = if text {
            // OpenText(FileName, Origin, StartRow, DataType, TextQualifier, ConsecutiveDelimiter, Tab, Semicolon, Comma, Space, Other, OtherChar,
            // FieldInfo, TextVisualLayout, DecimalSeparator, ThousandsSeparator, TrailingMinusNumbers, Local). A .csv is read as Excel reads it
            // from File > Open (comma, from its first line) whatever the delimiters and StartRow (Excel's answers); the Origin still counts.
            let coding = match (open_text_coding(int(1)?, ansi)?, int(1)?) {
                // A .csv with an Origin other than the system's code page by number is read byte by byte (`Coding::ByteByByte`).
                (crate::text_open::Coding::CodePage(page), Some(origin)) if csv && origin != i32::from(ansi) => {
                    crate::text_open::Coding::ByteByByte(page)
                }
                (coding, _) => coding,
            };
            let quote = match int(4)? {
                Some(-4142) => None,
                Some(2) => Some('\''),
                _ => Some('"'),
            };
            let (split, start_row) = if csv {
                (Split::comma(), 1)
            } else {
                let split = Split {
                    tab: flag(6),
                    semicolon: flag(7),
                    comma: flag(8),
                    space: flag(9),
                    other: if flag(10) { one_char(11) } else { None },
                    consecutive: flag(5),
                    quote,
                };
                (split, int(2)?.unwrap_or(1).max(1) as usize)
            };
            TextImport { coding, split, start_row, decimal: one_char(14), thousands: one_char(15) }
        } else {
            // Open(FileName, UpdateLinks, ReadOnly, Format, Password, WriteResPassword, IgnoreReadOnlyRecommended, Origin, Delimiter, ...):
            // a .csv is comma delimited whatever it holds; another text file is tab delimited.
            let coding = open_coding(int(7)?, ansi)?;
            let split = if csv { Split::comma() } else { Split { tab: true, quote: Some('"'), ..Split::default() } };
            TextImport { coding, split, start_row: 1, decimal: None, thousands: None }
        };
        let bytes = std::fs::read(&path).map_err(|e| HostError::new(1004, format!("'{file}' could not be found: {e}")))?;
        // A book by its first bytes (the zip of OOXML and OpenDocument, the compound file of .xls), whatever its name is.
        if bytes.starts_with(b"PK\x03\x04") || bytes.starts_with(&[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1]) {
            return Err(not_text());
        }
        let mut book = crate::text_open::text_workbook(&path, &bytes, &import, ansi)?;
        // A book opened from a text file is in the application's standard font, its columns of the standard width in it (Excel's new book).
        book.standard_font = self.workbooks[0].application_standard_font.clone();
        book.standard_font_size = self.workbooks[0].application_standard_font_size;
        let idx = self.workbooks.len();
        self.workbooks.push(book);
        self.active_wb = idx;
        Ok(Some(self.alloc(Obj::Workbook(idx))?))
    }

    /// A cell command needs a slide. Materialize it inside the same atomic batch and
    /// put it back before any observer, VBA statement or undo step can see it.
    /// A very hidden sheet cannot be restored by the binary HideSheet command.
    fn needs_hidden_slide(&self, rect: RangeRect) -> bool {
        let book = &self.workbooks[rect.wb];
        let sheet = &book.sheets[rect.sheet];
        rect.wb == 0 && book.applied_by_editor && !book.read_only && sheet.visible == 0
            && !sheet.protected && !sheet.other && !sheet.unread
    }

    fn edit_hidden_cells<T>(&mut self, rect: RangeRect, edit: impl FnOnce(&mut Self) -> Result<T, HostError>) -> Result<T, HostError> {
        let name = self.sheet_name(rect.wb, rect.sheet);
        let start = self.mutations.len();
        self.mutations.push(HostMutation::SetSheetHidden { sheet: name.clone(), hidden: false });
        self.workbooks[rect.wb].sheets[rect.sheet].visible = -1;
        let result = edit(self);
        self.workbooks[rect.wb].sheets[rect.sheet].visible = 0;
        if self.mutations.len() == start + 1 {
            self.mutations.truncate(start);
        } else {
            self.mutations.push(HostMutation::SetSheetHidden { sheet: name, hidden: true });
        }
        result
    }

    fn query_item(&mut self, args: &[Value]) -> Result<Option<Value>, HostError> {
        let q = &self.workbooks[0].queries;
        let i = match args {
            [Value::Text(n)] => q.iter().position(|v| v.0.eq_ignore_ascii_case(n)),
            [v] => usize::try_from(value_to_i32(v)?).ok().and_then(|n| n.checked_sub(1)),
            _ => return Err(HostError::new(450, "Expected a query name or index")),
        }
        .filter(|i| *i < q.len())
        .ok_or_else(|| HostError::new(9, "Unknown query"))?;
        Ok(Some(self.alloc(Obj::Query(i))?))
    }

    fn edit_query(&mut self, i: usize, name: String, formula: Option<String>, action: &str) -> Result<(), HostError> {
        let book = &self.workbooks[0];
        if book.read_only
            || !book.applied_by_editor
            || name.trim().is_empty()
            || name.len() > 255
            || formula.as_ref().is_some_and(|f| f.len() > 262144 || f.trim().is_empty())
            || book.queries.iter().enumerate().any(|(j, q)| j != i && q.0.eq_ignore_ascii_case(&name))
        {
            return Err(HostError::new(1004, "Invalid or duplicate query"));
        }
        self.mutations.push(HostMutation::QueryEdit {
            index: i,
            name: name.clone(),
            formula: formula.clone(),
            action: action.into(),
        });
        let preview = serde_json::to_vec(&self.mutations)
            .ok()
            .and_then(|req| self.host_vtable.invoke(ibis_vba_abi::HOST_OP_PIVOT_PREVIEW, &req))
            .filter(|(status, _)| *status == ibis_vba_abi::IBIS_VBA_OK)
            .and_then(|(_, bytes)| serde_json::from_slice::<Vec<SheetSnapshot>>(&bytes).ok());
        let Some(updated) = preview else {
            self.mutations.pop();
            return Err(HostError::new(1004, "Cannot apply workbook query"));
        };
        let q = &mut self.workbooks[0].queries;
        match action {
            "delete" => {
                q.remove(i);
                for obj in &mut self.objects {
                    if let Obj::Query(j) = obj {
                        if *j == i {
                            *obj = Obj::Deleted;
                        } else if *j > i {
                            *j -= 1;
                        }
                    }
                }
            }
            "add" => q.push((name, formula.unwrap())),
            "formula" => q[i].1 = formula.unwrap(),
            "refresh" => {
                for sheet in updated {
                    if let Some(tab) = self.workbooks[0].sheets.iter_mut().find(|t| t.name.eq_ignore_ascii_case(&sheet.name)) {
                        tab.cells = sheet.cells;
                    }
                }
            }
            _ => unreachable!(),
        }
        Ok(())
    }

    fn range_member(
        &mut self,
        rect: RangeRect,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if name == "clearcontents" && self.needs_hidden_slide(rect) {
            return self.edit_hidden_cells(rect, |host| host.range_member(rect, name, args));
        }
        let RangeRect { wb, sheet, r1, c1, r2, c2 } = rect;
        match name {
            "pivottable" if args.is_empty() => {
                let index = self.workbooks[wb].sheets[sheet].pivots.iter()
                    .position(|p| p.r1 <= r1 && r1 <= p.r2 && p.c1 <= c1 && c1 <= p.c2)
                    .ok_or_else(|| HostError::new(1004, "No PivotTable at cell"))?;
                self.alloc(Obj::PivotTable { wb, sheet, index }).map(Some)
            }
            "areas" => self.areas_member(&[rect],args).map(Some),
            "specialcells" => self.special_cells(rect,args).map(Some),
            "copyfromrecordset" => {
                let Some(Value::Object(h)) = args.first() else {
                    return Err(HostError::new(13, "Expected Recordset"));
                };
                let limit = |i| match args.get(i) {
                    None | Some(Value::Missing) => Ok(usize::MAX),
                    Some(v) => usize::try_from(value_to_i32(v)?)
                        .ok()
                        .filter(|&n| n > 0)
                        .ok_or_else(|| HostError::new(1004, "Invalid copy size")),
                };
                let (rows, cols) = (limit(1)?, limit(2)?);
                let values = self.sandbox_objects.copy_rows(*h, rows, cols, false)?;
                let Some(first) = values.first() else {
                    return Ok(Some(Value::Long(0)));
                };
                let end = r1 + values.len() as u32 - 1;
                let last = c1 + first.len() as u32 - 1;
                if end >= 1048576 || last >= 16384 {
                    return Err(HostError::new(1004, "Recordset exceeds sheet"));
                }
                self.ensure_writable(wb, sheet, r1, c1, end, last)?;
                for (r, row) in values.iter().enumerate() {
                    for (col, v) in row.iter().enumerate() {
                        let cell = if matches!(v, Value::Null) {
                            CellValJson::Empty
                        } else {
                            vba_to_json(v)
                        };
                        self.set_cell_value_internal(
                            wb,
                            sheet,
                            r1 + r as u32,
                            c1 + col as u32,
                            cell,
                        );
                    }
                }
                self.sandbox_objects.copy_rows(*h, rows, cols, true)?;
                Ok(Some(Value::Long(values.len() as i32)))
            }

            "value" | "value2" => {
                if r1 == r2 && c1 == c2 {
                    return Ok(Some(json_to_vba(&self.get_cell_val(wb, sheet, r1, c1))));
                }
                let rows = (r2 - r1 + 1) as usize;
                let cols = (c2 - c1 + 1) as usize;
                if rows.saturating_mul(cols) > 65_536 {
                    return Err(HostError::new(7, "Range.Value exceeds VBA array limit"));
                }
                let mut vals = Vec::with_capacity(rows * cols);
                for r in r1..=r2 {
                    for c in c1..=c2 {
                        vals.push(json_to_vba(&self.get_cell_val(wb, sheet, r, c)));
                    }
                }
                let arr = VbaArray::matrix(rows as i32, cols as i32, vals)
                    .ok_or_else(|| HostError::new(7, "Range.Value array creation failed"))?;
                Ok(Some(Value::Array(Box::new(arr))))
            }
            "text" => {
                // The text the cell shows (#252, `cell_text.rs`); of more than one cell, the one text they all show, or Null.
                let mut shown: Option<String> = None;
                for r in r1..=r2 {
                    for c in c1..=c2 {
                        let t = self.shown_text(wb, sheet, r, c);
                        match &shown {
                            None => shown = Some(t),
                            Some(s) if *s == t => {}
                            Some(_) => return Ok(Some(Value::Null)),
                        }
                        if (r - r1 + 1) * (c - c1 + 1) > 65_536 {
                            break;
                        }
                    }
                }
                Ok(Some(Value::Text(shown.unwrap_or_default())))
            }
            "formula" | "formula2" | "formulaarray" | "formulalocal" | "formular1c1" | "formular1c1local" => {
                let region = self.region();
                let read = |cell: &CellSnapshot| {
                    let Some(f) = cell.formula.as_deref() else { return json_to_vba(&cell.value) };
                    Value::Text(match name {
                        "formulalocal" => crate::local_terms::formula_local(f, &region),
                        "formular1c1" => crate::local_terms::a1_to_r1c1(f, cell.row, cell.col),
                        "formular1c1local" => crate::local_terms::formula_local(
                            &crate::local_terms::a1_to_r1c1(f, cell.row, cell.col), &region),
                        _ => f.to_owned(),
                    })
                };
                let cells = &self.workbooks[wb].sheets[sheet].cells;
                if name == "formulaarray" || (r1, c1) == (r2, c2) {
                    let cell = cells.iter().find(|c| (c.row, c.col) == (r1, c1));
                    return Ok(Some(cell.map(read).unwrap_or(Value::Empty)));
                }
                let (rows, cols) = (r2 - r1 + 1, c2 - c1 + 1);
                if u64::from(rows) * u64::from(cols) > 65_536 {
                    return Err(HostError::new(7, "Range.Formula exceeds VBA array limit"));
                }
                let mut values = vec![Value::Empty; (rows * cols) as usize];
                for cell in cells.iter().filter(|c| (r1..=r2).contains(&c.row) && (c1..=c2).contains(&c.col)) {
                    values[((cell.row - r1) * cols + cell.col - c1) as usize] = read(cell);
                }
                let array = VbaArray::matrix(rows as i32, cols as i32, values)
                    .ok_or_else(|| HostError::new(7, "Range.Formula array creation failed"))?;
                Ok(Some(Value::Array(Box::new(array))))
            }
            "hasformula" => {
                let count = self.workbooks[wb].sheets[sheet].cells.iter().filter(|c| {
                    (r1..=r2).contains(&c.row) && (c1..=c2).contains(&c.col) && (c.formula.is_some() || c.formula_hidden)
                }).count() as u64;
                let total = u64::from(r2 - r1 + 1) * u64::from(c2 - c1 + 1);
                Ok(Some(if count == 0 || count == total { Value::Boolean(count != 0) } else { Value::Null }))
            }
            "currentarray" => {
                let bounds = self.workbooks[wb].sheets[sheet]
                    .cells
                    .iter()
                    .find(|c| (c.row, c.col) == (r1, c1))
                    .and_then(|c| c.array_bounds);
                let (r1, c1, r2, c2) = bounds.unwrap_or((r1, c1, r1, c1));
                Ok(Some(self.alloc(Obj::Range {
                    wb,
                    sheet,
                    r1,
                    c1,
                    r2,
                    c2,
                })?))
            }
            "hasarray" => {
                let has = self.workbooks[wb].sheets[sheet]
                    .cells
                    .iter()
                    .find(|c| c.row == r1 && c.col == c1)
                    .is_some_and(|c| c.array_formula);
                Ok(Some(Value::Boolean(has)))
            }
            "hasspill" => {
                let has = self.workbooks[wb].sheets[sheet]
                    .cells
                    .iter()
                    .find(|c| c.row == r1 && c.col == c1)
                    .is_some_and(|c| c.spill_size.is_some());
                Ok(Some(Value::Boolean(has)))
            }
            "spillingtorange" => {
                let spill = self.workbooks[wb].sheets[sheet]
                    .cells
                    .iter()
                    .find(|c| c.row == r1 && c.col == c1)
                    .and_then(|c| c.spill_size);
                let Some((sr, sc)) = spill else {
                    return Err(HostError::new(1004, "Cell does not have a spill range"));
                };
                Ok(Some(self.alloc(Obj::Range {
                    wb,
                    sheet,
                    r1,
                    c1,
                    r2: r1 + sr.saturating_sub(1),
                    c2: c1 + sc.saturating_sub(1),
                })?))
            }
            "numberformat" | "numberformatlocal" => {
                let fmt = self.workbooks[wb].sheets[sheet]
                    .cells
                    .iter()
                    .find(|c| c.row == r1 && c.col == c1)
                    .and_then(|c| c.number_format.clone())
                    .unwrap_or_else(|| "General".to_owned());
                let fmt = if name == "numberformatlocal" { crate::local_terms::number_format_local(&fmt, &self.region()) } else { fmt };
                Ok(Some(Value::Text(fmt)))
            }
            "row" => Ok(Some(Value::Long((r1 + 1) as i32))),
            "column" => Ok(Some(Value::Long((c1 + 1) as i32))),
            "count" | "countlarge" => {
                let n = i64::from(r2 - r1 + 1) * i64::from(c2 - c1 + 1);
                if name == "countlarge" {
                    Ok(Some(Value::Double(n as f64)))
                } else {
                    Ok(Some(Value::Long(i32::try_from(n).map_err(|_|HostError::new(6,"Overflow"))?)))
                }
            }
            "address" => self.range_address(rect,args).map(Some),
            "offset" => {
                let dr = args.first().and_then(try_i32).unwrap_or(0);
                let dc = args.get(1).and_then(try_i32).unwrap_or(0);
                let nr1 = i64::from(r1) + i64::from(dr);
                let nc1 = i64::from(c1) + i64::from(dc);
                let nr2 = i64::from(r2) + i64::from(dr);
                let nc2 = i64::from(c2) + i64::from(dc);
                if nr1 < 0 || nc1 < 0 || nr2 >= 1_048_576 || nc2 >= 16_384 {
                    return Err(HostError::new(1004, "Range.Offset out of bounds"));
                }
                Ok(Some(self.alloc(Obj::Range {
                    wb,
                    sheet,
                    r1: nr1 as u32,
                    c1: nc1 as u32,
                    r2: nr2 as u32,
                    c2: nc2 as u32,
                })?))
            }
            "resize" => {
                let rows = args
                    .first()
                    .and_then(try_i32)
                    .unwrap_or((r2 - r1 + 1) as i32);
                let cols = args
                    .get(1)
                    .and_then(try_i32)
                    .unwrap_or((c2 - c1 + 1) as i32);
                if rows < 1 || cols < 1 {
                    return Err(HostError::new(1004, "Range.Resize dimensions must be >= 1"));
                }
                Ok(Some(self.alloc(Obj::Range {
                    wb,
                    sheet,
                    r1,
                    c1,
                    r2: r1 + (rows - 1) as u32,
                    c2: c1 + (cols - 1) as u32,
                })?))
            }
            "range" => Ok(Some(self.resolve_range(wb, sheet, Some((r1, c1)), args)?)),
            "cells" | "item" => Ok(Some(self.resolve_cells(
                wb,
                sheet,
                (r1, c1),
                Some(c2 - c1 + 1),
                args,
            )?)),
            "rows" => {
                if let Some(idx_val) = args.first().filter(|v| !matches!(v, Value::Missing)) {
                    let i = value_to_i32(idx_val)?;
                    if i < 1 {
                        return Err(HostError::new(1004, "Rows index must be >= 1"));
                    }
                    let rr = r1 + (i - 1) as u32;
                    return Ok(Some(self.alloc(Obj::Range { wb, sheet, r1: rr, c1, r2: rr, c2 })?));
                }
                Ok(Some(self.alloc(Obj::Range { wb, sheet, r1, c1, r2, c2 })?))
            }
            "columns" => {
                if let Some(idx_val) = args.first().filter(|v| !matches!(v, Value::Missing)) {
                    let i = value_to_i32(idx_val)?;
                    if i < 1 {
                        return Err(HostError::new(1004, "Columns index must be >= 1"));
                    }
                    let cc = c1 + (i - 1) as u32;
                    return Ok(Some(self.alloc(Obj::Range { wb, sheet, r1, c1: cc, r2, c2: cc })?));
                }
                Ok(Some(self.alloc(Obj::Range { wb, sheet, r1, c1, r2, c2 })?))
            }
            "entirerow" => Ok(Some(self.alloc(Obj::Range {
                wb,
                sheet,
                r1,
                c1: 0,
                r2,
                c2: 16_383,
            })?)),
            "entirecolumn" => Ok(Some(self.alloc(Obj::Range {
                wb,
                sheet,
                r1: 0,
                c1,
                r2: 1_048_575,
                c2,
            })?)),
            "end" => {
                let dir = args.first().and_then(try_i32).unwrap_or(-4121);
                let (er, ec) = self.range_end(wb, sheet, r1, c1, dir);
                Ok(Some(self.alloc(Obj::Range { wb, sheet, r1: er, c1: ec, r2: er, c2: ec })?))
            }
            "currentregion" => {
                let (cr1, cc1, cr2, cc2) = self.current_region(wb, sheet, r1, c1);
                Ok(Some(self.alloc(Obj::Range {
                    wb,
                    sheet,
                    r1: cr1,
                    c1: cc1,
                    r2: cr2,
                    c2: cc2,
                })?))
            }
            "font" => Ok(Some(self.alloc(Obj::Font { wb, sheet, r1, c1, r2, c2 })?)),
            "interior" => Ok(Some(self.alloc(Obj::Interior { wb, sheet, r1, c1, r2, c2 })?)),
            "borders" => Ok(Some(self.alloc(Obj::Borders { wb, sheet, r1, c1, r2, c2 })?)),
            "characters" => {
                let start = args.first().and_then(try_i32).unwrap_or(1).max(1) as usize;
                let len = args.get(1).and_then(try_i32).map(|n| n.max(0) as usize);
                Ok(Some(self.alloc(Obj::Characters {
                    wb,
                    sheet,
                    row: r1,
                    col: c1,
                    start,
                    len,
                })?))
            }
            "locked" => {
                let unlocked = self.workbooks[wb].sheets[sheet].cells.iter().filter(|cell| {
                    !cell.locked && (r1..=r2).contains(&cell.row) && (c1..=c2).contains(&cell.col)
                }).count() as u64;
                let total = u64::from(r2 - r1 + 1) * u64::from(c2 - c1 + 1);
                Ok(Some(if unlocked == 0 || unlocked == total { Value::Boolean(unlocked == 0) } else { Value::Null }))
            }
            "hidden" => {
                let hidden = self.workbooks[wb].sheets[sheet].hidden_rows.contains(&r1);
                Ok(Some(Value::Boolean(hidden)))
            }
            "mergecells" => {
                let merged = self.workbooks[wb].sheets[sheet]
                    .merged
                    .iter()
                    .any(|&(mr1, mc1, mr2, mc2)| r1 >= mr1 && r1 <= mr2 && c1 >= mc1 && c1 <= mc2);
                Ok(Some(Value::Boolean(merged)))
            }
            "merge" => {
                self.ensure_writable(wb, sheet, r1, c1, r2, c2)?;
                let sname = self.sheet_name(wb, sheet);
                let rect = (r1, c1, r2, c2);
                if !self.workbooks[wb].sheets[sheet].merged.contains(&rect) {
                    self.workbooks[wb].sheets[sheet].merged.push(rect);
                }
                self.record(wb, HostMutation::MergeCells { sheet: sname, r1, c1, r2, c2 });
                Ok(Some(Value::Empty))
            }
            "unmerge" => {
                self.ensure_writable(wb, sheet, r1, c1, r2, c2)?;
                let sname = self.sheet_name(wb, sheet);
                self.workbooks[wb].sheets[sheet]
                    .merged
                    .retain(|&(mr1, mc1, mr2, mc2)| mr2 < r1 || mr1 > r2 || mc2 < c1 || mc1 > c2);
                self.record(wb, HostMutation::UnmergeCells { sheet: sname, r1, c1, r2, c2 });
                Ok(Some(Value::Empty))
            }
            "clear" | "clearcontents" | "clearformats" => {
                self.ensure_writable(wb, sheet, r1, c1, r2, c2)?;
                let contents = name != "clearformats";
                let formats = name != "clearcontents";
                let sname = self.sheet_name(wb, sheet);
                for cell in &mut self.workbooks[wb].sheets[sheet].cells {
                    if cell.row >= r1 && cell.row <= r2 && cell.col >= c1 && cell.col <= c2 {
                        if contents {
                            cell.value = CellValJson::Empty;
                            cell.formula = None;
                            cell.formula_hidden = false;
                            cell.array_formula = false;
                            cell.array_bounds = None;
                            cell.dynamic_array = false;
                            cell.spill_size = None;
                        }
                        if formats {
                            cell.bold = None;
                            cell.italic = None;
                            cell.font_name = None;
                            cell.font_size = None;
                            cell.font_color = None;
                            cell.fill_color = None;
                            cell.number_format = None;
                            cell.border_style = None;
                        }
                    }
                }
                self.record(
                    wb,
                    HostMutation::ClearCells { sheet: sname, r1, c1, r2, c2, contents, formats },
                );
                Ok(Some(Value::Empty))
            }
            "copy" => {
                let rect = self.snapshot_rect(wb, sheet, r1, c1, r2, c2);
                if let Some(dest_arg) = args.first().filter(|v| !matches!(v, Value::Missing)) {
                    let (ds, dr1, dc1, dr2, dc2) =
                        self.extract_range_coords(wb, sheet, None, dest_arg)?;
                    self.paste_rect(RangeRect { wb, sheet: ds, r1: dr1, c1: dc1, r2: dr2, c2: dc2 }, &rect, -4104, false, false)?;
                } else {
                    self.clipboard = Some(rect);
                }
                Ok(Some(Value::Empty))
            }
            "pastespecial" => {
                let paste = match args.first().filter(|v| !matches!(v, Value::Missing)) {
                    Some(v) => value_to_i32(v)?,
                    None => -4104,
                };
                let operation = args.get(1).filter(|v| !matches!(v, Value::Missing)).map(value_to_i32).transpose()?.unwrap_or(-4142);
                if !matches!(paste, -4104 | -4163 | -4122 | -4123 | 11 | 12) || operation != -4142 {
                    return Err(HostError::new(1004, "Unsupported PasteSpecial type or operation"));
                }
                let flag = |i| args.get(i).is_some_and(|v| !matches!(v, Value::Missing) && value_truthy(v));
                let Some(rect) = self.clipboard.clone() else {
                    return Err(HostError::new(1004, "Clipboard is empty"));
                };
                self.paste_rect(RangeRect { wb, sheet, r1, c1, r2, c2 }, &rect, paste, flag(2), flag(3))?;
                Ok(Some(Value::Empty))
            }
            "insert" | "delete" if !(c1 == 0 && c2 == 16_383 || r1 == 0 && r2 == 1_048_575) => {
                self.shift_band(rect, name == "insert", args)
            }
            "insert" => {
                self.ensure_sheet_structure_writable(wb, sheet)?;
                let is_whole_row = whole_rows("Insert", (r1, c1, r2, c2))?;
                let sname = self.sheet_name(wb, sheet);
                if is_whole_row {
                    let count = r2 - r1 + 1;
                    for cell in &mut self.workbooks[wb].sheets[sheet].cells {
                        if cell.row >= r1 {
                            cell.row += count;
                        }
                    }
                    self.move_references(wb, sheet, Axis::Rows, r1, i64::from(count));
                    self.record(wb, HostMutation::InsertRows { sheet: sname, row: r1, count });
                } else {
                    let count = c2 - c1 + 1;
                    for cell in &mut self.workbooks[wb].sheets[sheet].cells {
                        if cell.col >= c1 {
                            cell.col += count;
                        }
                    }
                    self.move_references(wb, sheet, Axis::Columns, c1, i64::from(count));
                    self.record(wb, HostMutation::InsertCols { sheet: sname, col: c1, count });
                }
                Ok(Some(Value::Empty))
            }
            "delete" => {
                self.ensure_sheet_structure_writable(wb, sheet)?;
                let is_whole_row = whole_rows("Delete", (r1, c1, r2, c2))?;
                let sname = self.sheet_name(wb, sheet);
                if is_whole_row {
                    let count = r2 - r1 + 1;
                    self.workbooks[wb].sheets[sheet]
                        .cells
                        .retain(|c| c.row < r1 || c.row > r2);
                    for cell in &mut self.workbooks[wb].sheets[sheet].cells {
                        if cell.row > r2 {
                            cell.row -= count;
                        }
                    }
                    self.move_references(wb, sheet, Axis::Rows, r1, -i64::from(count));
                    self.record(wb, HostMutation::DeleteRows { sheet: sname, row: r1, count });
                } else {
                    let count = c2 - c1 + 1;
                    self.workbooks[wb].sheets[sheet]
                        .cells
                        .retain(|c| c.col < c1 || c.col > c2);
                    for cell in &mut self.workbooks[wb].sheets[sheet].cells {
                        if cell.col > c2 {
                            cell.col -= count;
                        }
                    }
                    self.move_references(wb, sheet, Axis::Columns, c1, -i64::from(count));
                    self.record(wb, HostMutation::DeleteCols { sheet: sname, col: c1, count });
                }
                Ok(Some(Value::Empty))
            }
            "find" | "findnext" | "findprevious" => self.range_find(RangeRect { wb, sheet, r1, c1, r2, c2 }, name, args),
            "replace" => self.range_replace(RangeRect { wb, sheet, r1, c1, r2, c2 }, args),
            "sort" => self.range_sort(RangeRect { wb, sheet, r1, c1, r2, c2 }, args),
            "autofill" => self.range_autofill(RangeRect { wb, sheet, r1, c1, r2, c2 }, args),
            "removeduplicates" => self.range_remove_duplicates(RangeRect { wb, sheet, r1, c1, r2, c2 }, args),
            "autofilter" => self.range_autofilter(RangeRect { wb, sheet, r1, c1, r2, c2 }, args),
            "calculate" => {
                recalculate_workbook(&mut self.workbooks[wb], Some(sheet));
                Ok(Some(Value::Empty))
            }
            "select" | "activate" => {
                self.ensure_shown(wb, sheet)?;
                self.workbooks[wb].active_sheet = sheet;
                self.workbooks[wb].selection = (r1, c1, r2, c2);
                self.record(wb, HostMutation::SetActiveSheet {
                    sheet: self.sheet_name(wb, sheet),
                    selection: Some((r1, c1, r2, c2)),
                });
                Ok(Some(Value::Empty))
            }
            "autofit" => Ok(Some(Value::Empty)),
            "addcomment" | "addcommentthreaded" => {
                self.ensure_writable(wb, sheet, r1, c1, r1, c1)?;
                let threaded = name == "addcommentthreaded";
                let txt = args.first().map(|v| v.text()).unwrap_or_default();
                let sname = self.sheet_name(wb, sheet);
                {
                    let cell = get_or_insert_cell_mut(&mut self.workbooks[wb].sheets[sheet], r1, c1);
                    if threaded {
                        cell.threaded_comment = Some(txt.clone());
                    } else {
                        cell.comment = Some(txt.clone());
                    }
                }
                self.record(
                    wb,
                    HostMutation::SetComment {
                        sheet: sname,
                        row: r1,
                        col: c1,
                        text: Some(txt),
                        threaded,
                    },
                );
                Ok(Some(self.alloc(Obj::Comment {
                    wb,
                    sheet,
                    row: r1,
                    col: c1,
                    threaded,
                })?))
            }
            "comment" => {
                let has = self.workbooks[wb].sheets[sheet]
                    .cells
                    .iter()
                    .find(|c| c.row == r1 && c.col == c1)
                    .is_some_and(|c| c.comment.is_some());
                if has {
                    Ok(Some(self.alloc(Obj::Comment {
                        wb,
                        sheet,
                        row: r1,
                        col: c1,
                        threaded: false,
                    })?))
                } else {
                    Ok(Some(Value::Nothing))
                }
            }
            "commentthreaded" => {
                let has = self.workbooks[wb].sheets[sheet]
                    .cells
                    .iter()
                    .find(|c| c.row == r1 && c.col == c1)
                    .is_some_and(|c| c.threaded_comment.is_some());
                if has {
                    Ok(Some(self.alloc(Obj::Comment {
                        wb,
                        sheet,
                        row: r1,
                        col: c1,
                        threaded: true,
                    })?))
                } else {
                    Ok(Some(Value::Nothing))
                }
            }
            "worksheet" | "parent" => Ok(Some(self.alloc(Obj::Worksheet { wb, sheet })?)),
            _ => Err(HostError::new(
                438,
                format!("Range does not support member '{name}'"),
            )),
        }
    }

    fn assign_values(&mut self, rect: RangeRect, value: &Value) -> Result<(),HostError> {
        let RangeRect { wb, sheet, r1, c1, r2, c2 } = rect;
        self.ensure_writable(wb, sheet, r1, c1, r2, c2)?;
        if let Value::Array(arr) = value {
            let bounds = arr.bounds();
            if bounds.len() == 2 {
                let (r_lo, r_hi) = bounds[0];
                let (c_lo, c_hi) = bounds[1];
                for r in r1..=r2 {
                    for c in c1..=c2 {
                        let ar = r_lo.checked_add((r - r1) as i32);
                        let ac = c_lo.checked_add((c - c1) as i32);
                        let v = if let (Some(ar),Some(ac)) = (ar,ac) && ar <= r_hi && ac <= c_hi {
                            arr.value_at(&[ar, ac]).unwrap_or(Value::Empty)
                        } else {
                            Value::Error(2042)
                        };
                        self.enter_value(wb, sheet, (r, c), (0, 0), &v)?;
                    }
                }
            } else if bounds.len() == 1 {
                let (lo, hi) = bounds[0];
                for r in r1..=r2 {
                    for c in c1..=c2 {
                        let ac = lo.checked_add((c - c1) as i32);
                        let v = if let Some(ac) = ac && ac <= hi {
                            arr.value_at(&[ac]).unwrap_or(Value::Empty)
                        } else {
                            Value::Error(2042)
                        };
                        self.enter_value(wb, sheet, (r, c), (0, 0), &v)?;
                    }
                }
            } else {return Err(HostError::new(13,"Expected a vector or matrix"))}
        } else {
            for r in r1..=r2 {
                for c in c1..=c2 {
                    self.enter_value(wb, sheet, (r, c), (r - r1, c - c1), value)?;
                }
            }
        }
        if self.calculation != -4135 {
            recalculate_workbook(&mut self.workbooks[wb], None);
        }
        Ok(())
    }

    fn set_range_member(
        &mut self,
        rect: RangeRect,
        name: &str,
        value: Value,
    ) -> Result<(), HostError> {
        if matches!(name, "value" | "value2" | "formula" | "formula2" | "formulalocal") && self.needs_hidden_slide(rect) {
            return self.edit_hidden_cells(rect, |host| host.set_range_member(rect, name, value));
        }
        let RangeRect { wb, sheet, r1, c1, r2, c2 } = rect;
        match name {
            "value" | "value2" => self.assign_values(rect, &value),
            "formula" | "formula2" | "formulalocal" => {
                self.ensure_writable(wb, sheet, r1, c1, r2, c2)?;
                let dynamic = name == "formula2";
                if let Value::Array(arr) = &value {
                    let bounds = arr.bounds();
                    if bounds.len() != 2 {
                        return Err(HostError::new(1004, "Expected a two-dimensional formula array"));
                    }
                    if u64::from(r2 - r1 + 1) * u64::from(c2 - c1 + 1) > 65_536 {
                        return Err(HostError::new(7, "Range.Formula exceeds VBA array limit"));
                    }
                    let region = self.region();
                    // Convert the entire input before recording any changes, even under On Error Resume Next.
                    let mut writes = Vec::new();
                    for r in r1..=r2 {
                        for c in c1..=c2 {
                            let mut element = bounds[0].0.checked_add((r - r1) as i32)
                                .zip(bounds[1].0.checked_add((c - c1) as i32))
                                .and_then(|(i, j)| arr.value_at(&[i, j])).unwrap_or(Value::Error(2042));
                            if name == "formulalocal" && let Value::Text(text) = &mut element && text.trim_start().starts_with('=') {
                                *text = crate::local_terms::formula_from_local(text, &region)?;
                            }
                            writes.push((r, c, element));
                        }
                    }
                    for (r, c, element) in writes {
                        if let Value::Text(f) = element {
                            self.store_formula(wb, sheet, r, c, &f, dynamic);
                        } else {
                            self.set_cell_value_internal(wb, sheet, r, c, vba_to_json(&element));
                        }
                    }
                    self.recalculate_after_batch(wb);
                    return Ok(());
                }
                let raw = value.text();
                // FormulaLocal is written in the region's terms (#252 R3): a separator not the region's is error 1004.
                let raw = if name == "formulalocal" && raw.trim_start().starts_with('=') { crate::local_terms::formula_from_local(&raw, &self.region())? } else { raw };
                for r in r1..=r2 {
                    for c in c1..=c2 {
                        // Written for the first cell: its references move with each cell, as in Excel.
                        let own = match raw.trim().strip_prefix('=') {
                            Some(f) if (r, c) != (r1, c1) => format!("={}", formula::shift(f, i64::from(r - r1), i64::from(c - c1))),
                            _ => raw.clone(),
                        };
                        self.set_cell_formula_internal(wb, sheet, r, c, &own, dynamic);
                    }
                }
                Ok(())
            }
            "formulaarray" => {
                self.ensure_writable(wb, sheet, r1, c1, r2, c2)?;
                let raw = value.text();
                let sname = self.sheet_name(wb, sheet);
                let formula = if raw.trim().starts_with('=') {
                    raw.trim().to_owned()
                } else {
                    format!("={}", raw.trim())
                };
                if formula.encode_utf16().count() > 255
                    || u64::from(r2 - r1 + 1) * u64::from(c2 - c1 + 1) > 65536
                {
                    return Err(HostError::new(
                        1004,
                        "Array formula exceeds supported limits",
                    ));
                }
                // Evaluate as array across the target range (r1..=r2, c1..=c2).
                let eval_res =
                    eval_formula_in_workbook(&self.workbooks[wb], sheet, r1, c1, &formula, true);
                let (scalar, arr_opt) =
                    eval_res.map_err(|_| HostError::new(1004, "Invalid array formula"))?;
                for r in r1..=r2 {
                    for c in c1..=c2 {
                        let dr = r - r1;
                        let dc = c - c1;
                        let val = if let Some((ar, ac, ref flat)) = arr_opt {
                            let rr = if ar == 1 { 0 } else { dr };
                            let cc = if ac == 1 { 0 } else { dc };
                            if rr < ar && cc < ac {
                                calc_to_json(&flat[(rr * ac + cc) as usize])
                            } else {
                                CellValJson::Error("#N/A".to_owned())
                            }
                        } else {
                            calc_to_json(&scalar)
                        };
                        let sh = &mut self.workbooks[wb].sheets[sheet];
                        let cell = get_or_insert_cell_mut(sh, r, c);
                        cell.formula = Some(formula.clone());
                        cell.array_formula = true;
                        cell.array_bounds = Some((r1, c1, r2, c2));
                        cell.dynamic_array = false;
                        cell.spill_size = None;
                        cell.value = val;
                    }
                }
                self.record(
                    wb,
                    HostMutation::SetCellFormula {
                        sheet: sname,
                        row: r1,
                        col: c1,
                        formula,
                        array_range: Some((r1, c1, r2, c2)),
                        dynamic_array: false,
                    },
                );
                Ok(())
            }
            "numberformat" | "numberformatlocal" => {
                self.ensure_writable(wb, sheet, r1, c1, r2, c2)?;
                let fmt = value.text();
                let fmt = if name == "numberformatlocal" { crate::local_terms::number_format_from_local(&fmt, &self.region()) } else { fmt };
                for r in r1..=r2 {
                    for c in c1..=c2 {
                        self.set_number_format(wb, sheet, r, c, &fmt);
                    }
                }
                Ok(())
            }
            "locked" => {
                self.ensure_sheet_structure_writable(wb, sheet)?;
                let locked = value_truthy(&value);
                let sh = &mut self.workbooks[wb].sheets[sheet];
                if !locked && u64::from(r2 - r1 + 1) * u64::from(c2 - c1 + 1) > 65_536 {
                    return Err(HostError::new(7, "Range.Locked exceeds VBA cell limit"));
                }
                let mut stored = HashSet::new();
                for cell in &mut sh.cells {
                    if (r1..=r2).contains(&cell.row) && (c1..=c2).contains(&cell.col) {
                        cell.locked = locked;
                        stored.insert((cell.row, cell.col));
                    }
                }
                // Empty cells are locked by default and need no explicit entry when relocking.
                if !locked {
                    for r in r1..=r2 {
                        for c in c1..=c2 {
                            if !stored.contains(&(r, c)) {
                                sh.cells.push(CellSnapshot { row: r, col: c, locked: false, ..Default::default() });
                            }
                        }
                    }
                }
                self.record(wb, HostMutation::SetLocked { sheet: self.sheet_name(wb, sheet), r1, c1, r2, c2, locked });
                Ok(())
            }
            "hidden" => {
                self.ensure_sheet_structure_writable(wb, sheet)?;
                let hidden = value_truthy(&value);
                let sname = self.sheet_name(wb, sheet);
                if c1 == 0 && c2 >= 16_383 {
                    for r in r1..=r2 {
                        let hr = &mut self.workbooks[wb].sheets[sheet].hidden_rows;
                        if hidden {
                            if !hr.contains(&r) {
                                hr.push(r);
                            }
                        } else {
                            hr.retain(|&x| x != r);
                        }
                        self.record(wb, HostMutation::SetRowHidden { sheet: sname.clone(), row: r, hidden });
                    }
                } else if r1 != 0 || r2 < 1_048_575 {
                    return Err(HostError::new(1004, "Range.Hidden is set for whole rows or whole columns only"));
                } else {
                    for c in c1..=c2 {
                        let hc = &mut self.workbooks[wb].sheets[sheet].hidden_cols;
                        if hidden {
                            if !hc.contains(&c) {
                                hc.push(c);
                            }
                        } else {
                            hc.retain(|&x| x != c);
                        }
                        self.record(wb, HostMutation::SetColHidden { sheet: sname.clone(), col: c, hidden });
                    }
                }
                Ok(())
            }
            _ => Err(HostError::new(
                438,
                format!("Range does not support writable property '{name}'"),
            )),
        }
    }

    fn snapshot_rect(
        &self,
        wb: usize,
        sheet: usize,
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
    ) -> ClipboardRect {
        let mut cells = Vec::new();
        for cell in &self.workbooks[wb].sheets[sheet].cells {
            if cell.row >= r1 && cell.row <= r2 && cell.col >= c1 && cell.col <= c2 {
                let mut rel = cell.clone();
                rel.row -= r1;
                rel.col -= c1;
                cells.push(rel);
            }
        }
        ClipboardRect {
            from: (r1, c1),
            rows: r2 - r1 + 1,
            cols: c2 - c1 + 1,
            cells,
        }
    }

    fn paste_rect(
        &mut self,
        RangeRect { wb, sheet, r1, c1, r2: bottom, c2: right }: RangeRect,
        rect: &ClipboardRect,
        paste: i32,
        skip_blanks: bool,
        transpose: bool,
    ) -> Result<(), HostError> {
        let (rows, cols) = if transpose { (rect.cols, rect.rows) } else { (rect.rows, rect.cols) };
        let (height, width) = (bottom - r1 + 1, right - c1 + 1);
        let (height, width) = if height == 1 && width == 1 {
            (rows, cols)
        } else if height % rows == 0 && width % cols == 0 {
            (height, width)
        } else {
            return Err(HostError::new(1004, "The copy area and the paste area aren't the same size"));
        };
        if r1 >= 1_048_576 || c1 >= 16_384 || height > 1_048_576 - r1 || width > 16_384 - c1 {
            return Err(HostError::new(1004, "Paste exceeds worksheet bounds"));
        }
        let copies = u64::from(height / rows) * u64::from(width / cols);
        if copies > 1 && copies.saturating_mul(rect.cells.len() as u64) > 65_536 {
            return Err(HostError::new(7, "Repeated paste exceeds VBA cell limit"));
        }
        let (r2, c2) = (r1 + height - 1, c1 + width - 1);
        self.ensure_writable(wb, sheet, r1, c1, r2, c2)?;
        let values_only = matches!(paste, -4163 | 12);
        let formats_only = paste == -4122;
        if !values_only && !formats_only && rect.cells.iter().any(|c| c.formula_hidden || c.array_formula) {
            return Err(HostError::new(1004, "Copying a hidden formula or an array formula is not supported yet"));
        }
        let sname = self.sheet_name(wb, sheet);
        let offset = |cell: &CellSnapshot| if transpose { (cell.col, cell.row) } else { (cell.row, cell.col) };
        if !formats_only && !skip_blanks {
            // Only visit existing cells in the sparse gaps between copied cells.
            let copied: HashSet<_> = rect.cells.iter().map(offset).collect();
            let old = self.workbooks[wb].sheets[sheet].cells.iter().map(|c| (c.row, c.col));
            let emptied: Vec<_> = old.filter(|&(r, c)| (r1..=r2).contains(&r) && (c1..=c2).contains(&c)
                && !copied.contains(&((r - r1) % rows, (c - c1) % cols))).collect();
            for (r, c) in emptied {
                self.set_cell_value_internal(wb, sheet, r, c, CellValJson::Empty);
            }
        }
        for src in &rect.cells {
            if skip_blanks && matches!(src.value, CellValJson::Empty) && src.formula.is_none() && !src.formula_hidden {
                continue;
            }
            let (dr, dc) = offset(src);
            for rr in (r1 + dr..=r2).step_by(rows as usize) {
                for cc in (c1 + dc..=c2).step_by(cols as usize) {
                    let distance = (i64::from(rr) - i64::from(rect.from.0 + src.row), i64::from(cc) - i64::from(rect.from.1 + src.col));
                    if !formats_only {
                        if !values_only && let Some(ref f) = src.formula {
                            let moved = formula::shift(f.strip_prefix('=').unwrap_or(f), distance.0, distance.1);
                            self.store_formula(wb, sheet, rr, cc, &format!("={moved}"), src.dynamic_array);
                        } else {
                            self.set_cell_value_internal(wb, sheet, rr, cc, src.value.clone());
                        }
                    }
                    if matches!(paste, -4104 | -4122 | 11 | 12) {
                        let all = matches!(paste, -4104 | -4122);
                        let cell = get_or_insert_cell_mut(&mut self.workbooks[wb].sheets[sheet], rr, cc);
                        if all {
                            cell.bold = src.bold;
                            cell.italic = src.italic;
                            cell.font_name = src.font_name.clone();
                            cell.font_size = src.font_size;
                            cell.font_color = src.font_color;
                            cell.fill_color = src.fill_color;
                            cell.border_style = src.border_style;
                        }
                        cell.number_format = src.number_format.clone();
                        if src.number_format.is_some() || all && (src.bold.is_some() || src.italic.is_some()
                            || src.font_color.is_some() || src.fill_color.is_some() || src.font_name.is_some()
                            || src.font_size.is_some() || src.border_style.is_some()) {
                            self.record(wb, HostMutation::SetCellStyle {
                                sheet: sname.clone(), row: rr, col: cc,
                                bold: src.bold.filter(|_| all), italic: src.italic.filter(|_| all),
                                font_name: src.font_name.clone().filter(|_| all), font_size: src.font_size.filter(|_| all),
                                font_color: src.font_color.filter(|_| all), fill_color: src.fill_color.filter(|_| all),
                                number_format: src.number_format.clone(), border_style: src.border_style.filter(|_| all),
                            });
                        }
                    }
                }
            }
        }
        if !formats_only { self.recalculate_after_batch(wb); }
        Ok(())
    }

    fn range_end(&self, wb: usize, sheet: usize, row: u32, col: u32, dir: i32) -> (u32, u32) {
        let is_filled = |r: u32, c: u32| -> bool {
            !matches!(self.get_cell_val(wb, sheet, r, c), CellValJson::Empty)
        };
        let (max_r, max_c) = self.used_bounds(wb, sheet).unwrap_or((row, col));
        match dir {
            -4121 => {
                // xlDown
                let start_filled = is_filled(row, col);
                if start_filled && is_filled(row + 1, col) {
                    let mut r = row + 1;
                    while r <= max_r && is_filled(r + 1, col) {
                        r += 1;
                    }
                    (r, col)
                } else {
                    for r in (row + 1)..=max_r {
                        if is_filled(r, col) {
                            return (r, col);
                        }
                    }
                    (max_r.max(row), col)
                }
            }
            -4162 => {
                // xlUp
                if row == 0 {
                    return (0, col);
                }
                let start_filled = is_filled(row, col);
                if start_filled && is_filled(row - 1, col) {
                    let mut r = row - 1;
                    while r > 0 && is_filled(r - 1, col) {
                        r -= 1;
                    }
                    (r, col)
                } else {
                    for r in (0..row).rev() {
                        if is_filled(r, col) {
                            return (r, col);
                        }
                    }
                    (0, col)
                }
            }
            -4161 => {
                // xlToRight
                let start_filled = is_filled(row, col);
                if start_filled && is_filled(row, col + 1) {
                    let mut c = col + 1;
                    while c <= max_c && is_filled(row, c + 1) {
                        c += 1;
                    }
                    (row, c)
                } else {
                    for c in (col + 1)..=max_c {
                        if is_filled(row, c) {
                            return (row, c);
                        }
                    }
                    (row, max_c.max(col))
                }
            }
            _ => {
                // xlToLeft (-4159)
                if col == 0 {
                    return (row, 0);
                }
                let start_filled = is_filled(row, col);
                if start_filled && is_filled(row, col - 1) {
                    let mut c = col - 1;
                    while c > 0 && is_filled(row, c - 1) {
                        c -= 1;
                    }
                    (row, c)
                } else {
                    for c in (0..col).rev() {
                        if is_filled(row, c) {
                            return (row, c);
                        }
                    }
                    (row, 0)
                }
            }
        }
    }

    fn used_bounds(&self, wb: usize, sheet: usize) -> Option<(u32, u32)> {
        let mut max_r = 0u32;
        let mut max_c = 0u32;
        let mut any = false;
        for cell in &self.workbooks[wb].sheets[sheet].cells {
            if !matches!(cell.value, CellValJson::Empty) || cell.formula.is_some() {
                max_r = max_r.max(cell.row);
                max_c = max_c.max(cell.col);
                any = true;
            }
        }
        any.then_some((max_r, max_c))
    }

    fn current_region(&self, wb: usize, sheet: usize, r0: u32, c0: u32) -> (u32, u32, u32, u32) {
        let filled: HashSet<(u32, u32)> = self.workbooks[wb].sheets[sheet]
            .cells
            .iter()
            .filter(|c| !matches!(c.value, CellValJson::Empty) || c.formula.is_some())
            .map(|c| (c.row, c.col))
            .collect();
        let (mut r1, mut c1, mut r2, mut c2) = (r0, c0, r0, c0);
        loop {
            let prev = (r1, c1, r2, c2);
            let er1 = r1.saturating_sub(1);
            let ec1 = c1.saturating_sub(1);
            let er2 = r2 + 1;
            let ec2 = c2 + 1;
            for &(r, c) in &filled {
                if r >= er1 && r <= er2 && c >= ec1 && c <= ec2 {
                    r1 = r1.min(r);
                    c1 = c1.min(c);
                    r2 = r2.max(r);
                    c2 = c2.max(c);
                }
            }
            if (r1, c1, r2, c2) == prev {
                break;
            }
        }
        (r1, c1, r2, c2)
    }

    fn range_replace(&mut self, rect: RangeRect, args: &[Value]) -> Result<Option<Value>, HostError> {
        let RangeRect { wb, sheet, r1, c1, r2, c2 } = rect;
        let what = args
            .first()
            .map(|v| v.text())
            .ok_or_else(|| HostError::new(449, "Range.Replace requires What"))?;
        let replacement = args
            .get(1)
            .map(|v| v.text())
            .ok_or_else(|| HostError::new(449, "Range.Replace requires Replacement"))?;
        let look_at = args.get(2).and_then(try_i32).unwrap_or(2);
        let match_case = args.get(4).is_some_and(value_truthy);
        let (max_r, max_c) = self.used_bounds(wb, sheet).unwrap_or((r1, c1));
        let eff_r2 = r2.min(max_r);
        let eff_c2 = c2.min(max_c);
        self.ensure_writable(wb, sheet, r1, c1, eff_r2, eff_c2)?;
        if args.len()>8 || args.iter().skip(5).any(|v| !matches!(v, Value::Missing) && value_truthy(v))
            || !matches!(look_at,1|2) || what.is_empty() {
            return Err(HostError::new(1004, "Invalid or unsupported Range.Replace argument"));
        }
        self.ensure_movable_formulas(wb, sheet, (r1, c1, eff_r2, eff_c2))?;
        let pattern = search::Search::replacement_pattern(what, match_case, look_at == 1);
        let mut budget = 32_000_000;
        let mut bytes = 16_777_216usize;
        let mut edits = Vec::new();
        // Stage all replacements so a later invalid result cannot partially edit the range.
        for cell in &self.workbooks[wb].sheets[sheet].cells {
            if !(r1..=eff_r2).contains(&cell.row) || !(c1..=eff_c2).contains(&cell.col) { continue; }
            let text = cell.formula.clone().unwrap_or_else(|| json_to_vba(&cell.value).text());
            if let Some(updated) = pattern.replace(&text, &replacement, &mut budget)? {
                bytes = bytes.checked_sub(updated.len()).ok_or_else(||HostError::new(1004,"Replacement limit"))?;
                edits.push((cell.row,cell.col,cell.formula.is_some(),cell.dynamic_array,updated));
            }
        }
        let any = !edits.is_empty();
        for (r,c,formula,dynamic,new_text) in edits {
            if formula || new_text.starts_with('=') {
                self.store_formula(wb, sheet, r, c, &new_text, dynamic);
            } else {
                let val = if new_text.is_empty() {CellValJson::Empty} else {
                    new_text.parse::<f64>().map(CellValJson::Number).unwrap_or(CellValJson::Text(new_text))
                };
                self.set_cell_value_internal(wb, sheet, r, c, val);
            }
        }
        if any { self.recalculate_after_batch(wb); }
        Ok(Some(Value::Boolean(any)))
    }

    fn ensure_movable_formulas(&self, wb: usize, sheet: usize, (r1, c1, r2, c2): (u32, u32, u32, u32)) -> Result<(), HostError> {
        if self.workbooks[wb].sheets[sheet].cells.iter().any(|cell| {
            (r1..=r2).contains(&cell.row) && (c1..=c2).contains(&cell.col)
                && (cell.formula_hidden || cell.array_formula || cell.spill_size.is_some())
        }) {
            return Err(HostError::new(1004, "Cannot move a hidden, array or spill formula"));
        }
        Ok(())
    }

    fn shift_band(
        &mut self,
        rect: RangeRect,
        insert: bool,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let RangeRect {
            wb,
            sheet,
            r1,
            c1,
            r2,
            c2,
        } = rect;
        self.ensure_sheet_structure_writable(wb, sheet)?;
        let fail = || {
            HostError::new(
                1004,
                "Invalid shift or range intersects a protected structure",
            )
        };
        if args.iter().skip(1).any(|v| !matches!(v, Value::Missing)) {
            return Err(fail());
        }
        let down = match args.first() {
            None | Some(Value::Missing) => c2 - c1 >= r2 - r1,
            Some(v) => match (insert, value_to_i32(v)?) {
                (true, -4121) | (false, -4162) => true,
                (true, -4161) | (false, -4159) => false,
                _ => return Err(fail()),
            },
        };
        if self.workbooks[wb].sheets[sheet].pivots.iter().any(|p| {
            p.cube_fields.is_some() && r1 <= p.r2 && p.r1 <= r2 && c1 <= p.c2 && p.c1 <= c2
        }) {
            return Err(fail());
        }
        // Excel edits the row item itself, irrespective of the shift direction.
        if (!insert || r1 == r2) && wb == 0 && self.workbooks[wb].applied_by_editor
            && let Some(index) = self.workbooks[wb].sheets[sheet].pivots.iter()
                .position(|p| c1 >= p.c1 && c2 <= p.c2 && (p.r1 < r1 || (!insert && p.r1 == r1 && (r1 == r2 || c1 == c2))) && r2 <= p.r2) {
            let name = self.workbooks[wb].sheets[sheet].pivots[index].name.clone();
            self.record(wb, HostMutation::EditPivotItem {
                sheet:self.sheet_name(wb,sheet), name, row:r1, last_row:r2, column:c1, last_column:c2, insert
            });
            self.preview_pivot(wb,sheet,index)?;
            return Ok(Some(Value::Boolean(true)));
        }
        // Excel expands ShiftUp inside a table body to the width of the table.
        // ShiftDown across only part of a table is an error.
        let (c1, c2) = if down && !insert {
            self.workbooks[wb].sheets[sheet].tables.iter()
                .find(|t| t.has_headers && t.filtered_columns.is_empty() && r1 > t.r1 && r2 <= t.r2.saturating_sub(u32::from(t.show_totals)) && c1 >= t.c1 && c2 <= t.c2)
                .map_or((c1,c2), |t| (t.c1,t.c2))
        } else { (c1,c2) };
        // When all data rows are deleted Excel retains one empty row. Cells
        // below the table move by the number of physically removed rows.
        if down && !insert && self.workbooks[wb].sheets[sheet].tables.iter().any(|t| {
            t.has_headers && t.filtered_columns.is_empty() && t.c1 == c1 && t.c2 == c2 && t.r1 + 1 == r1 && t.r2.saturating_sub(u32::from(t.show_totals)) == r2
        }) {
            self.ensure_writable(wb, sheet, r1, c1, r2, c2)?;
            if r2 > r1 {
                self.shift_band(RangeRect { c1, c2, r2: r2 - 1, ..rect }, false, &[Value::Long(-4162)])?;
            }
            self.range_member(RangeRect { c1, c2, r2: r1, ..rect }, "clearcontents", &[])?;
            self.recalculate_after_batch(wb);
            return Ok(Some(Value::Boolean(true)));
        }
        let (r1, r2) = if !down && !insert {
            self.workbooks[wb].sheets[sheet].tables.iter()
                .find(|t| t.has_headers && r1 >= t.r1 && r2 <= t.r2 && c1 >= t.c1 && c2 <= t.c2)
                .map_or((r1, r2), |t| (t.r1, t.r2))
        } else { (r1, r2) };
        let (axis, at, n, limit) = if down {
            (Axis::Rows, r1, r2 - r1 + 1, 1_048_576)
        } else {
            (Axis::Columns, c1, c2 - c1 + 1, 16_384)
        };
        let affected = |r: u32, c: u32| {
            if down {
                r >= r1 && (c1..=c2).contains(&c)
            } else {
                c >= c1 && (r1..=r2).contains(&r)
            }
        };
        let sh = &mut self.workbooks[wb].sheets[sheet];
        let overlaps = |top: u32, left: u32, bottom: u32, right: u32| {
            if down {
                bottom >= r1 && left <= c2 && right >= c1
            } else {
                right >= c1 && top <= r2 && bottom >= r1
            }
        };
        let removed = sh.pivots.iter().position(|p| !insert
            && (p.r1,p.c1,p.r2,p.c2) == (r1,c1,r2,c2)
            && p.layout.as_ref().is_some_and(|l| l.pages == 0));
        let broken = |a, b, c, d| {
            let (start, end) = if down { (a, c) } else { (b, d) };
            overlaps(a, b, c, d) && (!affected(a, b) || !affected(c, d) || if insert { end >= limit - n } else { start < at + n })
        };
        let body = |t: &TableSnapshot| down && t.has_headers && t.filtered_columns.is_empty()
            && c1 <= t.c1 && c2 >= t.c2 && r1 > t.r1 && r1 <= t.r2
            && if insert { t.r2 < limit - n } else { r2 <= t.r2.saturating_sub(u32::from(t.show_totals)) && t.r2 - t.r1 > n + u32::from(t.show_totals) };
        let column_edit = |t: &TableSnapshot| !down && t.has_headers && !(insert && t.fresh_filter)
            && r1 == t.r1 && r2 == t.r2 && at <= t.c2
            && if insert { at > t.c1 && t.c2 < limit - n }
               else { at >= t.c1 && c2 <= t.c2 && n <= t.c2 - t.c1 };
        if sh.merged.iter().any(|&(a, b, c, d)| {
            if !overlaps(a,b,c,d) { return false; }
            let (start, end) = if down { (a,c) } else { (b,d) };
            !affected(a,b) || !affected(c,d) || (insert && end >= limit-n)
                || (!insert && start < at+n && end >= at+n)
        })
            || sh.tables.iter().any(|t| !body(t) && !column_edit(t) && broken(t.r1, t.c1, t.r2, t.c2))
            || sh.pivots.iter().enumerate().any(|(i,t)| Some(i) != removed && broken(t.r1, t.c1, t.r2, t.c2))
            || sh.auto_filter.is_some_and(|(a, b, c, d)| broken(a, b, c, d))
            || sh.cells.iter().any(|c| {
                affected(c.row, c.col)
                    && (c.array_formula
                        || c.formula_hidden
                        || c.dynamic_array
                        || insert && (if down { c.row } else { c.col }) >= limit - n)
            })
        {
            return Err(fail());
        }
        let translate = |a: &mut u32, b: &mut u32, c: &mut u32, d: &mut u32| {
            if !affected(*a, *b) {
                return;
            }
            let (first, last) = if down { (a, c) } else { (b, d) };
            for pos in [first, last] {
                *pos = if insert { *pos + n } else { *pos - n };
            }
        };
        let mut headers = Vec::new();
        let mut deleted = Vec::new();
        for t in &mut sh.tables {
            if column_edit(t) {
                let mut names = sh.cells.iter().filter_map(|v| match &v.value {
                    CellValJson::Text(name) if v.row == t.r1 && (t.c1..=t.c2).contains(&v.col) => {
                        if !insert && (c1..=c2).contains(&v.col) { deleted.push((t.name.clone(), name.clone())); }
                        Some(name.clone())
                    }
                    _ => None,
                }).collect::<Vec<_>>();
                if insert {
                    let mut k = 1;
                    for col in c1..=c2 {
                        while names.iter().any(|v| *v == format!("列{k}")) { k += 1; }
                        let name = format!("列{k}");
                        names.push(name.clone());
                        headers.push(CellSnapshot { row: r1, col, value: CellValJson::Text(name), locked: false, ..Default::default() });
                        k += 1;
                    }
                    for c in &mut t.filtered_columns { if *c >= at { *c += n; } }
                    t.c2 += n;
                } else {
                    let filtered = !t.filtered_columns.is_empty();
                    t.filtered_columns.retain_mut(|c| {
                        if *c > c2 { *c -= n; true } else { *c < c1 }
                    });
                    if filtered && t.filtered_columns.is_empty() {
                        sh.hidden_rows.retain(|row| t.filtered_rows.binary_search(row).is_err());
                        t.filtered_rows.clear();
                        t.fresh_filter = false;
                    }
                    t.c2 -= n;
                }
                continue;
            }
            if body(t) {
                t.r2 = if insert { t.r2 + n } else { t.r2 - n };
            } else {
                translate(&mut t.r1, &mut t.c1, &mut t.r2, &mut t.c2);
            }
        }
        if let Some(index) = removed {
            sh.pivots.remove(index);
            for obj in &mut self.objects {
                match obj {
                    Obj::PivotTable { wb: w, sheet: s, index: i }
                    | Obj::PivotCache { wb: w, sheet: s, index: i }
                    | Obj::CubeFields { wb: w, sheet: s, index: i }
                    | Obj::CubeField { wb: w, sheet: s, index: i, .. }
                        if (*w, *s) == (wb, sheet) => {
                            if *i == index { *obj = Obj::Deleted; }
                            else if *i > index { *i -= 1; }
                        }
                    _ => {}
                }
            }
        }
        for p in &mut sh.pivots { translate(&mut p.r1,&mut p.c1,&mut p.r2,&mut p.c2); }
        if let Some((a,b,c,d))=&mut sh.auto_filter {translate(a,b,c,d);}
        sh.merged.retain_mut(|(a,b,c,d)| {
            if !affected(*a,*b) { return true; }
            let (start,end) = if down { (a,c) } else { (b,d) };
            if insert {
                *start += n;
                *end += n;
            } else if *start < at+n {
                return false;
            } else {
                *start -= n;
                *end -= n;
            }
            true
        });
        sh.cells.retain_mut(|cell| {
            if !affected(cell.row, cell.col) {
                return true;
            }
            let p = if down { &mut cell.row } else { &mut cell.col };
            if insert {
                *p += n;
            } else if *p < at + n {
                return false;
            } else {
                *p -= n;
            }
            true
        });
        sh.cells.extend(headers);
        let delta = if insert { i64::from(n) } else { -i64::from(n) };
        for obj in &mut self.objects {
            if !obj.sheet_mut().is_some_and(|(w, s)| (w, *s) == (wb, sheet)) {
                continue;
            }
            let fits = match obj {
                Obj::Range {
                    r1: a,
                    c1: b,
                    r2: c,
                    c2: d,
                    ..
                }
                | Obj::Font {
                    r1: a,
                    c1: b,
                    r2: c,
                    c2: d,
                    ..
                }
                | Obj::Interior {
                    r1: a,
                    c1: b,
                    r2: c,
                    c2: d,
                    ..
                }
                | Obj::Borders {
                    r1: a,
                    c1: b,
                    r2: c,
                    c2: d,
                    ..
                } => {
                    if down {
                        *b >= c1 && *d <= c2
                    } else {
                        *a >= r1 && *c <= r2
                    }
                }
                Obj::Characters { row, col, .. } | Obj::Comment { row, col, .. } => {
                    affected(*row, *col)
                }
                _ => false,
            };
            if fits && !obj.move_cells(axis, at, delta) {
                *obj = Obj::Deleted;
            }
        }
        let target = self.sheet_name(wb, sheet);
        let book = &mut self.workbooks[wb];
        let names: Vec<_> = book.sheets.iter().map(|s| s.name.clone()).collect();
        let rewrite = |f: &str, own: &str, named: bool| {
            let updated = formula::rewrite_structured(f, |table, spec| {
                deleted.iter().any(|(t, c)| t.eq_ignore_ascii_case(table) && spec.eq_ignore_ascii_case(&format!("[{c}]")))
                    .then(|| "#REF!".to_string())
            });
            formula::rewrite_references_in(&updated, &names, |a| {
                let fits = if down {
                    !a.whole_rows
                        && a.start.column.min(a.end.column) >= c1
                        && a.start.column.max(a.end.column) <= c2
                } else {
                    !a.whole_columns
                        && a.start.row.min(a.end.row) >= r1
                        && a.start.row.max(a.end.row) <= r2
                };
                if !fits || named && !formula::is_fixed(a) {
                    return Some(a.clone());
                }
                formula::adjust_area(a, own, &target, axis, at, delta)
            })
        };
        for tab in &mut book.sheets {
            for f in tab.cells.iter_mut().filter_map(|c| c.formula.as_mut()) {
                *f = format!("={}", rewrite(f.trim_start_matches('='), &tab.name, false));
            }
        }
        for name in &mut book.defined_names {
            name.refers_to = format!(
                "={}",
                rewrite(
                    name.refers_to.trim_start_matches('='),
                    name.scope_sheet.as_deref().unwrap_or(""),
                    true
                )
            );
        }
        self.record(
            wb,
            HostMutation::ShiftCells {
                sheet: target,
                range: (r1, c1, r2, c2),
                down,
                insert,
            },
        );
        self.recalculate_after_batch(wb);
        Ok(Some(Value::Boolean(true)))
    }

    fn range_sort(&mut self, rect: RangeRect, args: &[Value]) -> Result<Option<Value>, HostError> {
        let RangeRect { wb, sheet, r1, c1, r2, c2 } = rect;
        self.ensure_writable(wb, sheet, r1, c1, r2, c2)?;
        let given = |i: usize| args.get(i).filter(|v| !matches!(v, Value::Missing));
        let refused = |what: &str| Err(HostError::new(1004, format!("Range.Sort {what} is not supported yet")));
        if given(3).is_some() || (8..args.len()).any(|i| given(i).is_some()) {
            return refused("with Type or arguments after Header");
        }
        let mut keys = Vec::new();
        for (key, order) in [(0, 1), (2, 4), (5, 6)] {
            let column = match given(key) {
                None if key == 0 => c1,
                None if given(order).is_none() => continue,
                Some(Value::Object(h)) => match self.get_obj(*h) {
                    Some(Obj::Range { wb: kw, sheet: ks, c1: kc, .. }) if (kw, ks) == (wb, sheet) && (c1..=c2).contains(&kc) => kc,
                    _ => return refused("by a key outside the range"),
                },
                _ => return refused("without a range key"),
            };
            let direction = given(order).map(value_to_i32).transpose()?.unwrap_or(1);
            if !matches!(direction, 1 | 2) || keys.iter().any(|&(col, _)| col == column) {
                return Err(HostError::new(1004, "Invalid sort order or duplicate key"));
            }
            keys.push((column, direction));
        }
        let header = given(7).map(value_to_i32).transpose()?.unwrap_or(2); // 1=xlYes, 2=xlNo
        if !matches!(header, 1 | 2) {
            return refused("with Header:=xlGuess");
        }
        if (r1, c1) == (r2, c2) {
            return refused("of one cell (Excel sorts the cells around it)");
        }
        let start_row = if header == 1 { r1 + 1 } else { r1 };
        // (The empty rows below the last cell stay below.)
        let r2 = r2.min(self.used_bounds(wb, sheet).map_or(r1, |(row, _)| row));
        if start_row >= r2 {
            return Ok(Some(Value::Empty));
        }
        self.ensure_movable_formulas(wb, sheet, (start_row, c1, r2, c2))?;
        if self.workbooks[wb].sheets[sheet].merged.iter().any(|&(mr1, mc1, mr2, mc2)| mr1 <= r2 && mr2 >= start_row && mc1 <= c2 && mc2 >= c1) {
            return refused("of a range with merged cells");
        }

        // Compare cached results before any writes. Move the original formulas, including
        // their absolute references, using the displacement of each source row.
        let cells: std::collections::BTreeMap<_, _> = self.workbooks[wb].sheets[sheet].cells.iter()
            .filter(|c| (start_row..=r2).contains(&c.row) && (c1..=c2).contains(&c.col))
            .map(|c| ((c.row, c.col), c.clone())).collect();
        let mut rows: Vec<_> = (start_row..=r2).collect();
        rows.sort_by(|a, b| {
            for &(column, direction) in &keys {
                let va = cells.get(&(*a, column)).map_or(&CellValJson::Empty, |c| &c.value);
                let vb = cells.get(&(*b, column)).map_or(&CellValJson::Empty, |c| &c.value);
                let ord = cmp_cell_val(va, vb);
                if ord != Ordering::Equal {
                    let empty = matches!(va, CellValJson::Empty) || matches!(vb, CellValJson::Empty);
                    return if direction == 2 && !empty { ord.reverse() } else { ord };
                }
            }
            Ordering::Equal
        });
        for (to, from) in (start_row..=r2).zip(rows) {
            if to == from { continue; }
            for (&(_, c), _) in cells.range((to, c1)..=(to, c2)) {
                if !cells.contains_key(&(from, c)) {
                    self.set_cell_value_internal(wb, sheet, to, c, CellValJson::Empty);
                }
            }
            for (&(_, c), src) in cells.range((from, c1)..=(from, c2)) {
                if let Some(f) = &src.formula {
                    let moved = formula::shift(f.trim_start_matches('='), i64::from(to) - i64::from(from), 0);
                    self.store_formula(wb, sheet, to, c, &format!("={moved}"), src.dynamic_array);
                } else {
                    self.set_cell_value_internal(wb, sheet, to, c, src.value.clone());
                }
            }
        }
        self.recalculate_after_batch(wb);
        Ok(Some(Value::Empty))
    }

    fn range_autofill(&mut self, rect: RangeRect, args: &[Value]) -> Result<Option<Value>, HostError> {
        let RangeRect { wb, sheet, r1, c1, r2, c2 } = rect;
        let dest_arg = args
            .first()
            .ok_or_else(|| HostError::new(449, "AutoFill requires Destination"))?;
        let (ds, dr1, dc1, dr2, dc2) = self.extract_range_coords(wb, sheet, None, dest_arg)?;
        let fill_type = match args.get(1).filter(|v| !matches!(v, Value::Missing)) {
            Some(v) => value_to_i32(v)?,
            None => 0,
        }; // 0=xlFillDefault, 1=xlFillCopy, 2=xlFillSeries
        self.ensure_writable(wb, sheet, dr1, dc1, dr2, dc2)?;
        let refused = |what: &str| Err(HostError::new(1004, format!("Range.AutoFill {what} is not supported yet")));
        if !matches!(fill_type, 0..=2) {
            return refused("of this Type");
        }
        // Down or to the right, from the range itself.
        if ds != sheet || (dr1, dc1) != (r1, c1) || !((dr2 > r2 && dc2 == c2) || (dr2 == r2 && dc2 > c2)) {
            return refused("to a Destination that does not extend the range down or to the right");
        }
        self.ensure_movable_formulas(wb, sheet, (dr1, dc1, dr2, dc2))?;
        let vertical = dr2 > r2;
        let (first, last, start, end, dest) = if vertical { (c1, c2, r1, r2, dr2) } else { (r1, r2, c1, c2, dc2) };
        for line in first..=last {
            let coords = |i| if vertical { (i, line) } else { (line, i) };
            let mut seed = Vec::new();
            let mut formulas = Vec::new();
            for i in start..=end {
                let (r, c) = coords(i);
                let src = self.workbooks[wb].sheets[sheet].cells.iter().find(|cell| (cell.row, cell.col) == (r, c));
                seed.push(src.map_or(CellValJson::Empty, |cell| cell.value.clone()));
                formulas.push(src.and_then(|cell| cell.formula.clone().map(|f| (f, cell.dynamic_array))));
            }
            for i in end + 1..=dest {
                let (r, c) = coords(i);
                let index = (i - start) as usize;
                let offset = index % seed.len();
                if let Some((formula, dynamic)) = &formulas[offset] {
                    let shift = (index - offset) as i64;
                    let (down, right) = if vertical { (shift, 0) } else { (0, shift) };
                    let moved = formula::shift(formula.trim_start_matches('='), down, right);
                    self.store_formula(wb, sheet, r, c, &format!("={moved}"), *dynamic);
                } else {
                    self.set_cell_value_internal(wb, sheet, r, c, compute_autofill_value(&seed, index, fill_type));
                }
            }
        }
        self.recalculate_after_batch(wb);
        Ok(Some(Value::Empty))
    }

    fn range_remove_duplicates(&mut self, rect: RangeRect, args: &[Value]) -> Result<Option<Value>, HostError> {
        let RangeRect { wb, sheet, r1, c1, r2, c2 } = rect;
        self.ensure_writable(wb, sheet, r1, c1, r2, c2)?;
        if self.workbooks[wb].sheets[sheet].cells.iter().any(|c| (r1..=r2).contains(&c.row) && (c1..=c2).contains(&c.col) && (c.formula_hidden || c.array_formula)) {
            return Err(HostError::new(1004, "Range.RemoveDuplicates is not supported yet for a range with hidden or array formulas"));
        }
        let mut key_cols: Vec<u32> = Vec::new();
        if let Some(cols_arg) = args.first() {
            match cols_arg {
                Value::Array(arr) => {
                    for idx in arr.indices() {
                        if let Some(v) = arr.value_at(&idx)
                            && let Some(n) = try_i32(&v)
                                && n >= 1 {
                                    key_cols.push(c1 + (n - 1) as u32);
                                }
                    }
                }
                other => {
                    if let Some(n) = try_i32(other)
                        && n >= 1 {
                            key_cols.push(c1 + (n - 1) as u32);
                        }
                }
            }
        }
        if key_cols.is_empty() {
            key_cols.extend(c1..=c2);
        }
        let header = args.get(1).and_then(try_i32).unwrap_or(2); // 1=xlYes, 2=xlNo
        let start_row = if header == 1 { r1 + 1 } else { r1 };
        let mut seen: HashSet<Vec<String>> = HashSet::new();
        // The rows that stay, each cell with its value, and its formula (and whether that is an array's).
        type KeptCell = (CellValJson, Option<(String, bool)>);
        let mut kept: Vec<(u32, Vec<KeptCell>)> = Vec::new();
        for r in start_row..=r2 {
            let key: Vec<String> = key_cols
                .iter()
                .map(|&kc| json_to_vba(&self.get_cell_val(wb, sheet, r, kc)).text().to_lowercase())
                .collect();
            if seen.insert(key) {
                kept.push((r, (c1..=c2).map(|c| self.cell_content(wb, sheet, r, c)).collect()));
            }
        }
        // Calculated once, when all are in their places.
        let calculation = std::mem::replace(&mut self.calculation, -4135);
        for (i, (from, row)) in kept.iter().enumerate() {
            let to = start_row + i as u32;
            if to == *from {
                continue;
            }
            for (c, (value, formula)) in (c1..=c2).zip(row) {
                match formula {
                    // Its references move as in the command of the window (K0443).
                    Some((f, dynamic)) => {
                        let moved = ibis_calc::formula::shift_sorted(f.trim_start_matches('='), to as i64 - *from as i64);
                        self.set_cell_formula_internal(wb, sheet, to, c, &format!("={moved}"), *dynamic);
                        get_or_insert_cell_mut(&mut self.workbooks[wb].sheets[sheet], to, c).value = value.clone();
                    }
                    None => self.set_cell_value_internal(wb, sheet, to, c, value.clone()),
                }
            }
        }
        for r in (start_row + kept.len() as u32)..=r2 {
            for c in c1..=c2 {
                self.set_cell_value_internal(wb, sheet, r, c, CellValJson::Empty);
            }
        }
        self.calculation = calculation;
        if self.calculation != -4135 {
            recalculate_workbook(&mut self.workbooks[wb], None);
        }
        Ok(Some(Value::Empty))
    }

    /// A cell's value, and its formula with whether it is an array's.
    fn cell_content(&self, wb: usize, sheet: usize, row: u32, col: u32) -> (CellValJson, Option<(String, bool)>) {
        let cell = self.workbooks.get(wb).and_then(|b| b.sheets.get(sheet)).and_then(|s| s.cells.iter().find(|c| c.row == row && c.col == col));
        cell.map_or((CellValJson::Empty, None), |c| (c.value.clone(), c.formula.clone().map(|f| (f, c.dynamic_array || c.array_formula))))
    }

    fn preview_pivot(&mut self, wb: usize, sheet: usize, index: usize) -> Result<(), HostError> {
        if wb == 0 && self.workbooks[wb].applied_by_editor {
            let result = serde_json::to_vec(&self.mutations)
                .ok()
                .and_then(|req| {
                    self.host_vtable
                        .invoke(ibis_vba_abi::HOST_OP_PIVOT_PREVIEW, &req)
                })
                .filter(|(status, _)| *status == ibis_vba_abi::IBIS_VBA_OK)
                .and_then(|(_, bytes)| {
                    serde_json::from_slice::<SheetSnapshot>(&bytes).ok()
                });
            let Some(preview) = result.filter(|s| {
                s.pivots.get(index).is_some_and(|p| {
                    p.name == self.workbooks[wb].sheets[sheet].pivots[index].name
                })
            }) else {
                self.mutations.pop();
                return Err(HostError::new(1004, "PivotTable refresh failed"));
            };
            let tab = &mut self.workbooks[wb].sheets[sheet];
            tab.cells = preview.cells;
            tab.pivots = preview.pivots;
        }
        Ok(())
    }

    fn range_autofilter(&mut self, rect: RangeRect, args: &[Value]) -> Result<Option<Value>, HostError> {
        let RangeRect { wb, sheet, r1, c1, r2, c2 } = rect;
        self.ensure_sheet_structure_writable(wb, sheet)?;
        let sname = self.sheet_name(wb, sheet);
        let sh = &self.workbooks[wb].sheets[sheet];
        if let Some(index) = sh.tables.iter().position(|t| t.has_headers && t.r1 == r1
            && t.c1 == c1 && t.c2 == c2 && (r2 == t.r2 || r2 == t.r2.saturating_sub(u32::from(t.show_totals)))) {
            let invalid = || HostError::new(1004, "Invalid table filter");
            let field = args.first().and_then(try_i32).filter(|n| *n > 0).ok_or_else(invalid)? as u32;
            let col = c1.checked_add(field - 1).filter(|c| *c <= c2).ok_or_else(invalid)?;
            let table = &sh.tables[index];
            let operator = match args.get(2) {
                Some(Value::Missing) | None => 0,
                Some(v) => try_i32(v).ok_or_else(invalid)?,
            };
            let first = args.get(1).filter(|v| !matches!(v,Value::Missing));
            let second = args.get(3).filter(|v| !matches!(v,Value::Missing));
            let criteria = match (first,operator,second) {
                (None,0,None) => Vec::new(),
                (Some(Value::Array(a)),7,None) if a.bounds().len()==1 => {
                    let list:Vec<_> = a.indices().take(10_001).map(|idx|
                        a.value_at(&idx).map(|v|v.text()).ok_or_else(invalid)
                    ).collect::<Result<_,_>>()?;
                    if list.is_empty() || list.len()>10_000 {return Err(invalid())}
                    list
                }
                (Some(Value::Array(_)),_,_) => return Err(invalid()),
                (Some(v),0|7,None) => vec![v.text()],
                (Some(v),1|2,Some(w)) => vec![v.text(),w.text()],
                _ => return Err(invalid()),
            };
            if wb != 0 || !self.workbooks[wb].applied_by_editor {return Err(invalid())}
            let name=table.name.clone();
            self.record(wb, HostMutation::SetTableCriterion {sheet:sname,name:name.clone(),column:col,criteria,operator});
            let preview = serde_json::to_vec(&self.mutations).ok()
                .and_then(|req| self.host_vtable.invoke(ibis_vba_abi::HOST_OP_PIVOT_PREVIEW,&req))
                .filter(|(status,_)| *status == ibis_vba_abi::IBIS_VBA_OK)
                .and_then(|(_,bytes)| serde_json::from_slice::<SheetSnapshot>(&bytes).ok())
                .filter(|s| s.tables.get(index).is_some_and(|t| t.name == name));
            let Some(mut preview) = preview else {
                self.mutations.pop();
                return Err(invalid());
            };
            let sh = &mut self.workbooks[wb].sheets[sheet];
            sh.hidden_rows = preview.hidden_rows;
            sh.cells = preview.cells;
            let mut table = preview.tables.swap_remove(index);
            table.fresh_filter = !table.filtered_columns.is_empty();
            sh.tables[index] = table;
            return Ok(Some(Value::Boolean(true)));
        }
        if self.workbooks[wb].applied_by_editor {
            return Err(HostError::new(1004, "Expected a table range with a column filter"));
        }
        if args.is_empty() {
            let next = if self.workbooks[wb].sheets[sheet].auto_filter.is_some() {
                self.workbooks[wb].sheets[sheet].hidden_rows.clear();
                None
            } else {
                Some((r1, c1, r2, c2))
            };
            self.workbooks[wb].sheets[sheet].auto_filter = next;
            self.record(wb, HostMutation::SetAutoFilter { sheet: sname, range: next });
            return Ok(Some(Value::Empty));
        }

        self.workbooks[wb].sheets[sheet].auto_filter = Some((r1, c1, r2, c2));
        self.record(
            wb,
            HostMutation::SetAutoFilter {
                sheet: sname.clone(),
                range: Some((r1, c1, r2, c2)),
            },
        );
        let field = args.first().and_then(try_i32).unwrap_or(1).max(1) as u32;
        let col = c1 + field - 1;
        if let Some(crit_val) = args.get(1).filter(|v| !matches!(v, Value::Missing)) {
            let crit = crit_val.text();
            for r in (r1 + 1)..=r2 {
                let cell_val = self.get_cell_val(wb, sheet, r, col);
                let matched = matches_autofilter_criteria(&cell_val, &crit);
                let hr = &mut self.workbooks[wb].sheets[sheet].hidden_rows;
                if !matched {
                    if !hr.contains(&r) {
                        hr.push(r);
                    }
                } else {
                    hr.retain(|&x| x != r);
                }
                self.record(
                    wb,
                    HostMutation::SetRowHidden {
                        sheet: sname.clone(),
                        row: r,
                        hidden: !matched,
                    },
                );
            }
        }
        Ok(Some(Value::Empty))
    }
}

impl Host for ExcelHost {
    fn handles_reference_member_assignment(&self, object:ObjectHandle, name:&str) -> bool {
        self.sandbox_objects.object_type(object)==Some("Command") && name.eq_ignore_ascii_case("activeconnection")
    }

    fn debugger(&mut self) -> Option<&mut dyn Debugger> {
        self.debugger.as_mut().map(|d| d as &mut dyn Debugger)
    }

    fn call_declared_procedure(
        &mut self,
        library: &str,
        entry: &str,
        arguments: &mut [Value],
        by_ref: &[bool],
    ) -> Result<(Value, i32), HostError> {
        native_declare::invoke(library, entry, arguments, by_ref)
    }

    fn open_sequential_input(&mut self, path: &str) -> Result<SequentialInput, HostError> {
        self.open_shared_input(path, Default::default())
    }

    fn create_file_output(&mut self, path: &str, readable: bool) -> Result<std::fs::File, HostError> {
        self.open_shared_output(path, ibis_vba::FileWriteMode::Output { readable }, Default::default())
    }

    fn open_file_update(&mut self, path: &str, readable: bool) -> Result<std::fs::File, HostError> {
        self.open_shared_output(path, ibis_vba::FileWriteMode::Update { readable }, Default::default())
    }

    fn append_file_output(&mut self, path: &str) -> Result<std::fs::File, HostError> {
        self.open_shared_output(path, ibis_vba::FileWriteMode::Append, Default::default())
    }

    fn open_shared_input(&mut self, path: &str, lock: ibis_vba::FileLock) -> Result<SequentialInput, HostError> {
        sandbox::open_sequential_input(&self.sandbox_config, path, lock)
    }

    fn open_shared_output(&mut self, path: &str, mode: ibis_vba::FileWriteMode, lock: ibis_vba::FileLock) -> Result<std::fs::File, HostError> {
        sandbox::open_shared_output(&self.sandbox_config, path, mode, lock)
    }

    fn copy_file(&mut self, source: &str, destination: &str, limit: u32) -> Result<u32, HostError> {
        sandbox::copy_file(&self.sandbox_config, source, destination, limit)
    }

    fn file_modified_time(&mut self, path: &str) -> Result<SystemTime, HostError> {
        sandbox::file_modified_time(&self.sandbox_config, path)
    }

    fn file_attributes(&mut self, path: &str) -> Result<i16, HostError> {
        sandbox::file_attributes(&self.sandbox_config, path)
    }

    fn current_directory(&self, drive: Option<&str>) -> Result<String, HostError> {
        let folder = sandbox::resolve_sandbox_folder(&self.sandbox_config, ".")?;
        let path = folder.to_str().ok_or_else(|| HostError::new(76, "Path not found"))?;
        #[cfg(windows)]
        let path = path.strip_prefix(r"\\?\").filter(|p| p.as_bytes().get(1) == Some(&b':')).unwrap_or(path);
        if let Some(drive) = drive {
            let letter = drive.strip_suffix(':').unwrap_or(drive);
            if letter.len() != 1 || !letter.as_bytes()[0].is_ascii_alphabetic()
                || path.as_bytes().get(1) != Some(&b':')
                || !path.as_bytes()[0].eq_ignore_ascii_case(&letter.as_bytes()[0])
            {
                return Err(HostError::new(68, "Device unavailable"));
            }
        }
        Ok(path.to_owned())
    }

    fn matching_files(&mut self, pattern: &str, _attributes: i32) -> Result<Vec<String>, HostError> {
        sandbox::matching_files(&self.sandbox_config, pattern)
    }

    fn object_type(&self, object: ObjectHandle) -> Option<&'static str> {
        if let Some(t) = self.sandbox_objects.object_type(object) {
            return Some(t);
        }
        if let Some(t) = self.msxml_objects.object_type(object) {
            return Some(t);
        }
        if self.array_lists.contains_handle(object) {
            return Some("ArrayList");
        }
        match self.get_obj(object)? {
            Obj::Application => Some("Application"),
            Obj::Queries => Some("Queries"),
            Obj::Query(_) => Some("WorkbookQuery"),
            Obj::Workbooks => Some("Workbooks"),
            Obj::Workbook(_) => Some("Workbook"),
            Obj::Worksheets { .. } => Some("Sheets"),
            Obj::Worksheet { .. } => Some("Worksheet"),
            Obj::Multi{collection:true,..}=>Some("Areas"),
            Obj::Multi{collection:false,..} | Obj::Range { .. } => Some("Range"),
            Obj::Font { .. } => Some("Font"),
            Obj::Interior { .. } => Some("Interior"),
            Obj::Borders { .. } => Some("Borders"),
            Obj::Characters { .. } | Obj::ShapeCharacters { .. } => Some("Characters"),
            Obj::ListObjects { .. } => Some("ListObjects"),
            Obj::ListObject { .. } => Some("ListObject"),
            Obj::ChartObjects { .. } => Some("ChartObjects"),
            Obj::ChartObject { .. } => Some("ChartObject"),
            Obj::Chart { .. } => Some("Chart"),
            Obj::ChartTitle { .. } => Some("ChartTitle"),
            Obj::PivotTables { .. } => Some("PivotTables"),
            Obj::PivotCache { .. } => Some("PivotCache"),
            Obj::CubeFields { .. } => Some("CubeFields"),
            Obj::CubeField { .. } => Some("CubeField"),
            Obj::PivotTable { .. } => Some("PivotTable"),
            Obj::Shapes { .. } => Some("Shapes"),
            Obj::Shape { .. } => Some("Shape"),
            Obj::TextFrame { .. } => Some("TextFrame"),
            Obj::PageSetup { .. } => Some("PageSetup"),
            Obj::Names { .. } => Some("Names"),
            Obj::Name { .. } => Some("Name"),
            Obj::Comment { threaded: false, .. } => Some("Comment"),
            Obj::Comment { threaded: true, .. } => Some("CommentThreaded"),
            Obj::WorksheetFunction => Some("WorksheetFunction"),
            Obj::Deleted => None,
        }
    }

    fn global_parameters(&self, name: &str) -> &'static [&'static str] {
        match name {
            "intersect" | "union" => &address::ARGS,
            "range" => &["cell1", "cell2"],
            "cells" => &["rowindex", "columnindex"],
            "createobject" => &["class", "servername"],
            _ => &[],
        }
    }

    fn writable_parameters(&self, object: ObjectHandle, name: &str, count: usize) -> Result<Vec<(usize, i16, bool)>, HostError> {
        Ok(self.sandbox_objects.output_position(object, name)
            .filter(|&i| i < count).map(|i| vec![(i, 12, true)]).unwrap_or_default())
    }

    fn member_with_references(
        &mut self, object: ObjectHandle, name: &str, args: &[Value],
        references: &[Option<usize>], values: &[&Value],
    ) -> Result<(Value, Vec<Value>), HostError> {
        let output = self.sandbox_objects.output_position(object, name)
            .ok_or_else(|| HostError::new(438, "Unsupported output parameter"))?;
        let command = self.sandbox_objects.object_type(object)==Some("Command");
        let options = if output == 1 || command {
            match args.get(2) {
                None | Some(Value::Missing) => 1,
                Some(v) => value_to_i32(v)?,
            }
        } else { 1 };
        if command && (args.len()>3 || args.get(1).is_some_and(|v|!matches!(v, Value::Missing)) || !matches!(options,-1 | 1 | 128 | 129))
            || !command && (args.len() > 2 * output + 1 || !matches!(options, -1 | 1 | 128 | 129)) {
            return Err(HostError::new(450, "Invalid ADO arguments"));
        }
        self.sandbox_objects.records_affected = -1;
        let result = self.member(object, name, &args[..output])?
            .ok_or_else(|| HostError::new(438, "Unknown ADO method"))?;
        let mut updates: Vec<Value> = values.iter().map(|v| (*v).clone()).collect();
        if let Some(Some(slot)) = references.get(output) {
            updates[*slot] = Value::Long(self.sandbox_objects.records_affected);
        }
        Ok((if options >= 128 { Value::Nothing } else { result }, updates))
    }

    fn member_parameters(&self, object: ObjectHandle, name: &str) -> &'static [&'static str] {
        if matches!(name,"intersect"|"union") && matches!(self.get_obj(object),Some(Obj::Application)){return &address::ARGS;}
        if self.sandbox_objects.object_type(object)==Some("Command") {
            match name {
                "createparameter" => return &["name","type","direction","size","value"],
                "execute" => return &["recordsaffected","parameters","options"],
                _=>{}
            }
        }
        match self.sandbox_objects.output_position(object, name) {
            Some(1) => return &["commandtext", "recordsaffected", "options"],
            Some(0) => return &["recordsaffected"],
            _ => {}
        }
        if matches!(self.get_obj(object), Some(Obj::Shapes { .. })) && name == "addchart2" {
            return &["style", "xlcharttype", "left", "top", "width", "height", "newlayout"];
        }
        if matches!(self.get_obj(object), Some(Obj::Queries)) && name == "add" {
            return &["name", "formula", "description"];
        }
        if let Some(Obj::Workbooks) = self.get_obj(object) {
            return match name {
                "open" => &crate::text_open::OPEN_PARAMETERS,
                "opentext" => &crate::text_open::OPEN_TEXT_PARAMETERS,
                _ => &[],
            };
        }
        if let Some(Obj::Range { .. }|Obj::Multi { .. }) = self.get_obj(object) {
            return match name {
                "specialcells" => &["type","value"],
                "find" => &[
                    "what",
                    "after",
                    "lookin",
                    "lookat",
                    "searchorder",
                    "searchdirection",
                    "matchcase", "matchbyte", "searchformat",
                ],
                "findnext" | "findprevious" => &["after"],
                "replace" => &["what", "replacement", "lookat", "searchorder", "matchcase", "matchbyte", "searchformat", "replaceformat"],
                "sort" => &[
                    "key1", "order1", "key2", "type", "order2", "key3", "order3", "header",
                ],
                "autofill" => &["destination", "type"],
                "removeduplicates" => &["columns", "header"],
                "autofilter" => &["field", "criteria1", "operator", "criteria2"],
                "copy" => &["destination"],
                "pastespecial" => &["paste", "operation", "skipblanks", "transpose"],
                "insert" | "delete" => &["shift"],
                "offset" => &["rowoffset", "columnoffset"],
                "resize" => &["rowsize", "columnsize"],
                "address" => &["rowabsolute", "columnabsolute", "referencestyle", "external", "relativeto"],
                _ => &[],
            };
        }
        if let Some(Obj::ListObjects { .. }) = self.get_obj(object)
            && name == "add" {
                return &[
                    "sourcetype",
                    "source",
                    "linksource",
                    "xllistobjecthasheaders",
                    "destination",
                ];
            }
        if let Some(Obj::Names { .. }) = self.get_obj(object)
            && name == "add" {
                // (The parameters between them are not supported: without their names, naming one stays an error.)
                return &["name", "refersto", "", "", "", "", "", "", "", "referstor1c1"];
            }
        if let Some(Obj::Worksheets { .. }) = self.get_obj(object)
            && name == "add" {
                return &["before", "after", "count", "type"];
            }
        &[]
    }

    fn global(&mut self, name: &str, arguments: &[Value]) -> Result<Option<Value>, HostError> {
        if let Some(c) = excel_constant(name) {
            return Ok(Some(Value::Long(c)));
        }
        let wb = self.active_wb;
        let active_sheet = self.workbooks[wb].active_sheet;
        match name {
            "intersect" | "union" if arguments.len() > 30 => Err(HostError::new(450,"Expected at most 30 ranges")),
            "intersect" | "union" => self.combine(arguments,name=="intersect").map(Some),
            "application" => Ok(Some(self.alloc(Obj::Application)?)),
            "thisworkbook" => Ok(Some(self.alloc(Obj::Workbook(0))?)),
            "activeworkbook" => Ok(Some(self.alloc(Obj::Workbook(wb))?)),
            "workbooks" => {
                let h = self.alloc(Obj::Workbooks)?;
                if arguments.is_empty() {
                    Ok(Some(h))
                } else {
                    let Value::Object(oh) = h else { unreachable!() };
                    self.default_member(oh, arguments)
                }
            }
            "worksheets" | "sheets" => {
                let h = self.alloc(Obj::Worksheets { wb, all: name == "sheets" })?;
                if arguments.is_empty() {
                    Ok(Some(h))
                } else {
                    let Value::Object(oh) = h else { unreachable!() };
                    self.default_member(oh, arguments)
                }
            }
            "activesheet" => Ok(Some(self.alloc(Obj::Worksheet { wb, sheet: active_sheet })?)),
            "activecell" => {
                let (r1, c1, _, _) = self.workbooks[wb].selection;
                Ok(Some(self.alloc(Obj::Range {
                    wb,
                    sheet: active_sheet,
                    r1,
                    c1,
                    r2: r1,
                    c2: c1,
                })?))
            }
            "selection" => {
                let (r1, c1, r2, c2) = self.workbooks[wb].selection;
                Ok(Some(self.alloc(Obj::Range {
                    wb,
                    sheet: active_sheet,
                    r1,
                    c1,
                    r2,
                    c2,
                })?))
            }
            "range" => Ok(Some(self.resolve_range(wb, active_sheet, None, arguments)?)),
            "cells" => Ok(Some(self.resolve_cells(wb, active_sheet, (0, 0), None, arguments)?)),
            "rows" => {
                if let Some(arg) = arguments.first() {
                    let i = value_to_i32(arg)?;
                    if i < 1 {
                        return Err(HostError::new(1004, "Rows index must be >= 1"));
                    }
                    let r = (i - 1) as u32;
                    return Ok(Some(self.alloc(Obj::Range {
                        wb,
                        sheet: active_sheet,
                        r1: r,
                        c1: 0,
                        r2: r,
                        c2: 16_383,
                    })?));
                }
                Ok(Some(self.alloc(Obj::Range {
                    wb,
                    sheet: active_sheet,
                    r1: 0,
                    c1: 0,
                    r2: 1_048_575,
                    c2: 16_383,
                })?))
            }
            "columns" => {
                if let Some(arg) = arguments.first() {
                    let c = match arg {
                        Value::Text(s) => crate::excel_calc::parse_col_letters(s.trim())
                            .ok_or_else(|| HostError::new(1004, format!("Invalid column '{s}'")))?,
                        _ => {
                            let i = value_to_i32(arg)?;
                            if i < 1 {
                                return Err(HostError::new(1004, "Columns index must be >= 1"));
                            }
                            (i - 1) as u32
                        }
                    };
                    return Ok(Some(self.alloc(Obj::Range {
                        wb,
                        sheet: active_sheet,
                        r1: 0,
                        c1: c,
                        r2: 1_048_575,
                        c2: c,
                    })?));
                }
                Ok(Some(self.alloc(Obj::Range {
                    wb,
                    sheet: active_sheet,
                    r1: 0,
                    c1: 0,
                    r2: 1_048_575,
                    c2: 16_383,
                })?))
            }
            "names" => self.names(wb, None, arguments),
            "worksheetfunction" => Ok(Some(self.alloc(Obj::WorksheetFunction)?)),
            "evaluate" => {
                let expr = arguments
                    .first()
                    .map(|v| v.text())
                    .ok_or_else(|| HostError::new(449, "Evaluate requires an expression"))?;
                Ok(Some(self.evaluate(wb, active_sheet, &expr)?))
            }
            "createobject" => Ok(Some(self.create_object(arguments)?)),
            "shell" => Err(HostError::new(
                70,
                "Permission denied: VBA Shell command is disabled by the security sandbox",
            )),
            _ => {
                // The code names of the macro's own workbook (e.g. `Sheet1`), whichever is active; a sheet's name is not one.
                let book = &self.workbooks[0];
                if let Some(sheet) = book.sheets.iter().position(|s| !s.code_name.is_empty() && s.code_name.eq_ignore_ascii_case(name)) {
                    return Ok(Some(self.alloc(Obj::Worksheet { wb: 0, sheet })?));
                }
                let numbered = name.strip_prefix("sheet").is_some_and(|n| !n.is_empty() && n.bytes().all(|b| b.is_ascii_digit()));
                if book.applied_by_editor && (numbered || book.file_code_names.iter().any(|c| c.eq_ignore_ascii_case(name))) {
                    let why = if book.code_names_unknown {
                        "sheets were added, moved, deleted or renamed since the workbook was opened. Save it and open it again, or use Worksheets(\"name\")"
                    } else {
                        "no sheet of the workbook has it. Use Worksheets(\"name\")"
                    };
                    return Err(HostError::new(1004, format!("The code name '{name}' cannot be used: {why}")));
                }
                Ok(None)
            }
        }
    }

    fn member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if let Some(res) = self.sandbox_objects.member(
            &self.sandbox_config,
            &self.host_vtable,
            object,
            name,
            arguments,
        )? {
            return Ok(Some(res));
        }
        if let Some(res) = self.msxml_objects.member(object, name, arguments)? {
            return Ok(Some(res));
        }
        if self.array_lists.contains_handle(object) {
            return self.array_lists.member(object, name, arguments);
        }

        let Some(obj) = self.get_obj(object) else {
            return Ok(None);
        };
        self.check_call(&obj, name, false, arguments.iter().any(|v| !matches!(v, Value::Missing)))?;

        match obj {
            Obj::Application => match name {
                "name" => Ok(Some(Value::Text("ibisOffice".to_owned()))),
                "version" => Ok(Some(Value::Text("16.0".to_owned()))),
                "operatingsystem" => Ok(Some(Value::Text(std::env::consts::OS.to_owned()))),
                "screenupdating" => Ok(Some(Value::Boolean(self.screen_updating))),
                "displayalerts" => Ok(Some(Value::Boolean(self.display_alerts))),
                "enableevents" => Ok(Some(Value::Boolean(self.enable_events))),
                "calculation" => Ok(Some(Value::Long(self.calculation))),
                "statusbar" => Ok(Some(Value::Text(self.status_bar.clone()))),
                "cutcopymode" => Ok(Some(Value::Boolean(self.clipboard.is_some()))),
                "calculate" => {
                    recalculate_workbook(&mut self.workbooks[self.active_wb], None);
                    Ok(Some(Value::Empty))
                }
                "wait" => Ok(Some(Value::Boolean(true))),
                "workbooks" | "worksheets" | "sheets" | "activeworkbook" | "thisworkbook"
                | "activesheet" | "activecell" | "selection" | "range" | "cells"
                | "worksheetfunction" | "evaluate" | "names" | "intersect" | "union" => self.global(name, arguments),
                _ => Err(HostError::new(
                    438,
                    format!("Application does not support member '{name}'"),
                )),
            },
            Obj::Workbooks => match name {
                "count" => Ok(Some(Value::Long((self.workbooks.len() - self.closed.len()) as i32))),
                "open" | "opentext" => self.open_file_as_workbook(name == "opentext", arguments),
                "item" => self.default_member(object, arguments),
                "add" => {
                    let idx = self.workbooks.len();
                    self.workbooks.push(WorkbookSnapshot {
                        name: format!("Book{}.xlsx", idx + 1),
                        sheets: vec![SheetSnapshot {
                            name: "Sheet1".to_owned(),
                            code_name: "Sheet1".to_owned(),
                            ..SheetSnapshot::shown()
                        }],
                        ..WorkbookSnapshot::default()
                    });
                    self.active_wb = idx;
                    Ok(Some(self.alloc(Obj::Workbook(idx))?))
                }
                _ => Err(HostError::new(
                    438,
                    format!("Workbooks does not support member '{name}'"),
                )),
            },
            Obj::Queries => match name {
                "item" | "" => self.query_item(arguments),
                "count" => Ok(Some(Value::Long(self.workbooks[0].queries.len() as i32))),
                "add" => {
                    let [n, f] = arguments else {
                        return Err(HostError::new(450, "Expected Name and Formula"));
                    };
                    let i = self.workbooks[0].queries.len();
                    self.edit_query(i, n.text(), Some(f.text()), "add")?;
                    Ok(Some(self.alloc(Obj::Query(i))?))
                }
                _ => Err(HostError::new(438, "Unknown Queries member")),
            },
            Obj::Query(i) => {
                let (n, f) = self.workbooks[0].queries[i].clone();
                match name {
                    "name" => Ok(Some(Value::Text(n))),
                    "formula" => Ok(Some(Value::Text(f))),
                    "refresh" | "delete" if arguments.is_empty() => {
                        self.edit_query(i, n, None, name)?;
                        Ok(Some(Value::Empty))
                    }
                    _ => Err(HostError::new(438, "Unknown WorkbookQuery member")),
                }
            }
            Obj::Workbook(wb) => match name {
                "queries" if wb==0 => if arguments.is_empty(){Ok(Some(self.alloc(Obj::Queries)?))}else{self.query_item(arguments)},
                "updatelink" | "refreshall" => {
                    use std::io::Read;
                    let fail = || HostError::new(1004, "Cannot refresh this workbook link");
                    if wb != 0 || self.workbooks[wb].read_only { return Err(fail()); }
                    let all = name == "refreshall";
                    if arguments.len() > if all { 0 } else { 2 } {
                        return Err(HostError::new(450, "Wrong number of arguments"));
                    }
                    if let Some(v) = arguments.get(1) && !matches!(v, Value::Missing) && value_to_i32(v)? != 1 {
                        return Err(fail());
                    }
                    let selected = match arguments.first() {
                        Some(Value::Text(s)) => Some(s),
                        None | Some(Value::Missing) => None,
                        _ => return Err(fail()),
                    };
                    let mut links = Vec::new();
                    let mut remaining = 16 * 1024 * 1024_u64;
                    for (index,file) in self.workbooks[wb].external_names.iter().enumerate() {
                        if selected.is_some_and(|s| !s.eq_ignore_ascii_case(file)) { continue; }
                        if !file.to_ascii_lowercase().ends_with(".xlsx") || file.contains(['/', '\\', ':']) {
                            return Err(fail());
                        }
                        let path = sandbox::resolve_sandbox_file(&self.sandbox_config, file, false)?;
                        let input = std::fs::File::open(path).map_err(|_| fail())?;
                        if !input.metadata().map_err(|_| fail())?.is_file() { return Err(fail()); }
                        let mut data = Vec::new();
                        input.take(remaining+1).read_to_end(&mut data).map_err(|_| fail())?;
                        remaining = remaining.checked_sub(data.len() as u64).ok_or_else(fail)?;
                        links.push(HostMutation::RefreshLink { index, data });
                    }
                    if all {
                        for (index, (name, _)) in self.workbooks[wb].queries.iter().enumerate() {
                            links.push(HostMutation::QueryEdit {
                                index,
                                name: name.clone(),
                                formula: None,
                                action: "refresh".into(),
                            });
                        }
                    }
                    if selected.is_some() && links.is_empty() { return Err(HostError::new(1004, "Unknown workbook link")); }
                    let mark = self.mutations.len();
                    if !self.workbooks[wb].applied_by_editor { return Err(fail()); }
                    let saved = self.workbooks[wb].sheets.clone();
                    self.mutations.extend(links);
                    if self.mutations.len() > mark {
                        // Replay the entire pending batch so subsequent statements see recalculated cells.
                        let preview = serde_json::to_vec(&self.mutations).ok()
                            .and_then(|req| self.host_vtable.invoke(ibis_vba_abi::HOST_OP_PIVOT_PREVIEW, &req))
                            .filter(|(status, _)| *status == ibis_vba_abi::IBIS_VBA_OK)
                            .and_then(|(_,bytes)| serde_json::from_slice::<Vec<SheetSnapshot>>(&bytes).ok());
                        let Some(updated) = preview else {
                            self.mutations.truncate(mark);
                            return Err(fail());
                        };
                        for sheet in updated {
                            if let Some(tab) = self.workbooks[wb].sheets.iter_mut().find(|t| t.name.eq_ignore_ascii_case(&sheet.name)) {
                                tab.cells = sheet.cells;
                            }
                        }
                    }
                    if all {
                        for (sheet,tab) in saved.iter().enumerate() {
                            for index in 0..tab.pivots.len() {
                                let result = self.alloc(Obj::PivotTable { wb, sheet, index })
                                    .and_then(|o| match o {
                                        Value::Object(h) => self.member(h, "refreshtable", &[]),
                                        _ => Err(fail()),
                                    });
                                if let Err(e) = result {
                                    self.mutations.truncate(mark);
                                    self.workbooks[wb].sheets = saved;
                                    return Err(e);
                                }
                            }
                        }
                    }
                    Ok(Some(Value::Empty))
                }
                "name" => Ok(Some(Value::Text(self.workbooks[wb].name.clone()))),
                "fullname" => Ok(Some(Value::Text(
                    self.workbooks[wb]
                        .path
                        .clone()
                        .unwrap_or_else(|| self.workbooks[wb].name.clone()),
                ))),
                "path" => {
                    let dir = self.workbooks[wb]
                        .path
                        .as_deref()
                        .and_then(|p| std::path::Path::new(p).parent())
                        .map(|p| p.to_string_lossy().into_owned())
                        .unwrap_or_default();
                    Ok(Some(Value::Text(dir)))
                }
                "readonly" => Ok(Some(Value::Boolean(self.workbooks[wb].read_only))),
                "saved" => Ok(Some(Value::Boolean(self.mutations.is_empty()))),
                "worksheets" | "sheets" => {
                    let h = self.alloc(Obj::Worksheets { wb, all: name == "sheets" })?;
                    if arguments.is_empty() {
                        Ok(Some(h))
                    } else {
                        let Value::Object(oh) = h else { unreachable!() };
                        self.default_member(oh, arguments)
                    }
                }
                "activesheet" => {
                    let si = self.workbooks[wb].active_sheet;
                    Ok(Some(self.alloc(Obj::Worksheet { wb, sheet: si })?))
                }
                "names" => self.names(wb, None, arguments),
                "activate" => {
                    self.active_wb = wb;
                    Ok(Some(Value::Empty))
                }
                "close" => {
                    // A book the macro opened goes (#252); the macro's own book stays (its window is the editor's).
                    if wb != 0 {
                        self.closed.insert(wb);
                        if self.active_wb == wb {
                            self.active_wb = (0..self.workbooks.len()).rev().find(|i| !self.closed.contains(i)).unwrap_or(0);
                        }
                    }
                    Ok(Some(Value::Empty))
                }
                _ => Err(HostError::new(
                    438,
                    format!("Workbook does not support member '{name}'"),
                )),
            },
            Obj::Worksheets { wb, all } => match name {
                "count" => Ok(Some(Value::Long(self.workbooks[wb].sheets.iter().filter(|s| all || !s.other).count() as i32))),
                "item" => self.default_member(object, arguments),
                "add" => {
                    if self.workbooks[wb].read_only {
                        return Err(HostError::new(1004, "Cannot add sheet to read-only workbook"));
                    }
                    // Add(Before, After, Count, Type): before the active sheet when neither place is given (Excel).
                    let refused = |what: &str| HostError::new(1004, format!("Worksheets.Add {what}"));
                    let given = |i: usize| arguments.get(i).filter(|v| !matches!(v, Value::Missing));
                    let beside = |v: &Value| match v {
                        Value::Object(h) => match self.get_obj(*h) {
                            Some(Obj::Worksheet { wb: of, sheet }) if of == wb => Ok(sheet),
                            _ => Err(refused("beside what is not a sheet of the workbook")),
                        },
                        _ => Err(refused("beside what is not a sheet")),
                    };
                    let (at, after) = match (given(0), given(1)) {
                        (Some(_), Some(_)) => return Err(refused("with both Before and After")),
                        (Some(v), None) => (beside(v)?, false),
                        (None, Some(v)) => (beside(v)? + 1, true),
                        (None, None) => (self.workbooks[wb].active_sheet, false),
                    };
                    let count = given(2).map(value_to_i32).transpose()?.unwrap_or(1);
                    if !(1..=255).contains(&count) {
                        return Err(refused("with that Count"));
                    }
                    // xlWorksheet (-4167).
                    if given(3).map(value_to_i32).transpose()?.is_some_and(|kind| kind != -4167) {
                        return Err(refused("of a sheet that is not a worksheet is not supported yet"));
                    }
                    // Each one is put in the same place, so that the last one made is the first of them; that one is active and answered.
                    let (mut before, mut behind) = ((!after).then(|| self.sheet_name(wb, at)), after.then(|| self.sheet_name(wb, at - 1)));
                    for _ in 0..count {
                        let name = self.add_sheet(wb, at);
                        self.record(wb, HostMutation::AddSheet { name: name.clone(), before: before.take(), after: behind.take() });
                        before = Some(name);
                    }
                    Ok(Some(self.alloc(Obj::Worksheet { wb, sheet: at })?))
                }
                _ => Err(HostError::new(
                    438,
                    format!("Worksheets does not support member '{name}'"),
                )),
            },
            Obj::Worksheet { wb, sheet } => match name {
                "name" => Ok(Some(Value::Text(self.workbooks[wb].sheets[sheet].name.clone()))),
                "codename" if self.workbooks[wb].code_names_unknown => {
                    Err(HostError::new(1004, "Worksheet.CodeName is not known: save the workbook and open it again"))
                }
                "codename" => Ok(Some(Value::Text(
                    self.workbooks[wb].sheets[sheet].code_name.clone(),
                ))),
                "index" => Ok(Some(Value::Long((sheet + 1) as i32))),
                "visible" => Ok(Some(Value::Long(self.workbooks[wb].sheets[sheet].visible))),
                "protectcontents" => Ok(Some(Value::Boolean(
                    self.workbooks[wb].sheets[sheet].protected,
                ))),
                "autofiltermode" => Ok(Some(Value::Boolean(
                    self.workbooks[wb].sheets[sheet].auto_filter.is_some(),
                ))),
                "filtermode" => Ok(Some(Value::Boolean(
                    !self.workbooks[wb].sheets[sheet].hidden_rows.is_empty(),
                ))),
                "range" => Ok(Some(self.resolve_range(wb, sheet, None, arguments)?)),
                "cells" => Ok(Some(self.resolve_cells(wb, sheet, (0, 0), None, arguments)?)),
                "rows" => {
                    if let Some(arg) = arguments.first() {
                        let i = value_to_i32(arg)?;
                        if i < 1 {
                            return Err(HostError::new(1004, "Rows index must be >= 1"));
                        }
                        let r = (i - 1) as u32;
                        return Ok(Some(self.alloc(Obj::Range {
                            wb,
                            sheet,
                            r1: r,
                            c1: 0,
                            r2: r,
                            c2: 16_383,
                        })?));
                    }
                    Ok(Some(self.alloc(Obj::Range {
                        wb,
                        sheet,
                        r1: 0,
                        c1: 0,
                        r2: 1_048_575,
                        c2: 16_383,
                    })?))
                }
                "columns" => {
                    if let Some(arg) = arguments.first() {
                        let c = match arg {
                            Value::Text(s) => crate::excel_calc::parse_col_letters(s.trim())
                                .ok_or_else(|| HostError::new(1004, format!("Invalid column '{s}'")))?,
                            _ => {
                                let i = value_to_i32(arg)?;
                                if i < 1 {
                                    return Err(HostError::new(1004, "Columns index must be >= 1"));
                                }
                                (i - 1) as u32
                            }
                        };
                        return Ok(Some(self.alloc(Obj::Range {
                            wb,
                            sheet,
                            r1: 0,
                            c1: c,
                            r2: 1_048_575,
                            c2: c,
                        })?));
                    }
                    Ok(Some(self.alloc(Obj::Range {
                        wb,
                        sheet,
                        r1: 0,
                        c1: 0,
                        r2: 1_048_575,
                        c2: 16_383,
                    })?))
                }
                "usedrange" => {
                    let (mut r1, mut c1, mut r2, mut c2) = (u32::MAX, u32::MAX, 0u32, 0u32);
                    for c in &self.workbooks[wb].sheets[sheet].cells {
                        if !matches!(c.value, CellValJson::Empty) || c.formula.is_some() {
                            r1 = r1.min(c.row);
                            c1 = c1.min(c.col);
                            r2 = r2.max(c.row);
                            c2 = c2.max(c.col);
                        }
                    }
                    if r1 == u32::MAX {
                        r1 = 0;
                        c1 = 0;
                    }
                    Ok(Some(self.alloc(Obj::Range { wb, sheet, r1, c1, r2, c2 })?))
                }
                "listobjects" => {
                    let h = self.alloc(Obj::ListObjects { wb, sheet })?;
                    if arguments.is_empty() {
                        Ok(Some(h))
                    } else {
                        let Value::Object(oh) = h else { unreachable!() };
                        self.default_member(oh, arguments)
                    }
                }
                "chartobjects" => {
                    let h = self.alloc(Obj::ChartObjects { wb, sheet })?;
                    if arguments.is_empty() {
                        Ok(Some(h))
                    } else {
                        let Value::Object(oh) = h else { unreachable!() };
                        self.default_member(oh, arguments)
                    }
                }
                "pivottables" => {
                    let h = self.alloc(Obj::PivotTables { wb, sheet })?;
                    if arguments.is_empty() {
                        Ok(Some(h))
                    } else {
                        let Value::Object(oh) = h else { unreachable!() };
                        self.default_member(oh, arguments)
                    }
                }
                "shapes" => {
                    let h = self.alloc(Obj::Shapes { wb, sheet })?;
                    if arguments.is_empty() {
                        Ok(Some(h))
                    } else {
                        let Value::Object(oh) = h else { unreachable!() };
                        self.default_member(oh, arguments)
                    }
                }
                "pagesetup" => Ok(Some(self.alloc(Obj::PageSetup { wb, sheet })?)),
                "names" => self.names(wb, Some(sheet), arguments),
                "evaluate" => {
                    let expr = arguments
                        .first()
                        .map(|v| v.text())
                        .ok_or_else(|| HostError::new(449, "Worksheet.Evaluate requires an expression"))?;
                    Ok(Some(self.evaluate(wb, sheet, &expr)?))
                }
                "activate" | "select" => {
                    self.ensure_shown(wb, sheet)?;
                    self.workbooks[wb].active_sheet = sheet;
                    let sname = self.sheet_name(wb, sheet);
                    self.record(wb, HostMutation::SetActiveSheet { sheet: sname, selection: None });
                    Ok(Some(Value::Empty))
                }
                "calculate" => {
                    recalculate_workbook(&mut self.workbooks[wb], Some(sheet));
                    Ok(Some(Value::Empty))
                }
                "protect" => {
                    self.ensure_shown(wb, sheet)?;
                    if self.workbooks[wb].read_only {
                        return Err(HostError::new(1004, "Workbook is read-only"));
                    }
                    self.workbooks[wb].sheets[sheet].protected = true;
                    let sname = self.sheet_name(wb, sheet);
                    self.record(wb, HostMutation::SetSheetProtected { sheet: sname, protected: true });
                    Ok(Some(Value::Empty))
                }
                "unprotect" => {
                    self.ensure_shown(wb, sheet)?;
                    if self.workbooks[wb].read_only {
                        return Err(HostError::new(1004, "Workbook is read-only"));
                    }
                    self.workbooks[wb].sheets[sheet].protected = false;
                    let sname = self.sheet_name(wb, sheet);
                    self.record(wb, HostMutation::SetSheetProtected { sheet: sname, protected: false });
                    Ok(Some(Value::Empty))
                }
                "delete" => {
                    self.ensure_shown(wb, sheet)?;
                    if self.workbooks[wb].read_only {
                        return Err(HostError::new(1004, "Workbook is read-only"));
                    }
                    if !self.workbooks[wb].sheets.iter().enumerate().any(|(i, s)| i != sheet && s.visible == -1) {
                        return Err(HostError::new(1004, "Cannot delete the last visible sheet"));
                    }
                    let sname = self.sheet_name(wb, sheet);
                    self.remove_sheet(wb, sheet);
                    self.record(wb, HostMutation::DeleteSheet { name: sname });
                    Ok(Some(Value::Empty))
                }
                _ => Err(HostError::new(
                    438,
                    format!("Worksheet does not support member '{name}'"),
                )),
            },
            Obj::Multi{wb,sheet,parts,collection}=>{
                let parts:Vec<_>=parts.iter().map(|a|RangeRect{wb,sheet,..*a}).collect();
                self.multi_member(&parts,collection,name,arguments)
            }
            Obj::Range { wb, sheet, r1, c1, r2, c2 } => {
                self.range_member(RangeRect { wb, sheet, r1, c1, r2, c2 }, name, arguments)
            }
            Obj::Font { wb, sheet, r1, c1, .. } => {
                let cell = self.workbooks[wb].sheets[sheet]
                    .cells
                    .iter()
                    .find(|c| c.row == r1 && c.col == c1);
                match name {
                    "bold" => Ok(Some(Value::Boolean(cell.and_then(|c| c.bold).unwrap_or(false)))),
                    "italic" => Ok(Some(Value::Boolean(cell.and_then(|c| c.italic).unwrap_or(false)))),
                    "size" => Ok(Some(Value::Double(cell.and_then(|c| c.font_size).unwrap_or(11.0)))),
                    "name" => Ok(Some(Value::Text(
                        cell.and_then(|c| c.font_name.clone())
                            .unwrap_or_else(|| "Calibri".to_owned()),
                    ))),
                    "color" => Ok(Some(Value::Long(
                        rgb_to_ole_color(cell.and_then(|c| c.font_color).unwrap_or(0)) as i32,
                    ))),
                    _ => Err(HostError::new(438, format!("Font does not support '{name}'"))),
                }
            }
            Obj::Interior { wb, sheet, r1, c1, .. } => {
                let cell = self.workbooks[wb].sheets[sheet]
                    .cells
                    .iter()
                    .find(|c| c.row == r1 && c.col == c1);
                match name {
                    "color" => Ok(Some(Value::Long(
                        rgb_to_ole_color(cell.and_then(|c| c.fill_color).unwrap_or(0xFF_FFFF)) as i32,
                    ))),
                    "colorindex" => Ok(Some(Value::Long(if cell.and_then(|c| c.fill_color).is_some() {
                        1
                    } else {
                        -4142
                    }))),
                    _ => Err(HostError::new(438, format!("Interior does not support '{name}'"))),
                }
            }
            Obj::Borders { wb, sheet, r1, c1, .. } => {
                let cell = self.workbooks[wb].sheets[sheet]
                    .cells
                    .iter()
                    .find(|c| c.row == r1 && c.col == c1);
                match name {
                    "linestyle" => Ok(Some(Value::Long(
                        cell.and_then(|c| c.border_style).unwrap_or(-4142),
                    ))),
                    _ => Err(HostError::new(438, format!("Borders does not support '{name}'"))),
                }
            }
            Obj::Characters { wb, sheet, row, col, start, len } => {
                let full = json_to_vba(&self.get_cell_val(wb, sheet, row, col)).text();
                let chars: Vec<char> = full.chars().collect();
                let s_idx = start.saturating_sub(1).min(chars.len());
                let slice: String = match len {
                    Some(l) => chars[s_idx..(s_idx + l).min(chars.len())].iter().collect(),
                    None => chars[s_idx..].iter().collect(),
                };
                match name {
                    "text" => Ok(Some(Value::Text(slice))),
                    "count" => Ok(Some(Value::Long(slice.chars().count() as i32))),
                    "font" => Ok(Some(self.alloc(Obj::Font {
                        wb,
                        sheet,
                        r1: row,
                        c1: col,
                        r2: row,
                        c2: col,
                    })?)),
                    _ => Err(HostError::new(438, format!("Characters does not support '{name}'"))),
                }
            }
            Obj::ListObjects { wb, sheet } => match name {
                "count" => Ok(Some(Value::Long(
                    self.workbooks[wb].sheets[sheet].tables.len() as i32,
                ))),
                "item" => self.default_member(object, arguments),
                "add" => {
                    self.ensure_sheet_structure_writable(wb, sheet)?;
                    let src = arguments
                        .get(1)
                        .ok_or_else(|| HostError::new(449, "ListObjects.Add requires Source"))?;
                    let (_, r1, c1, r2, c2) = self.extract_range_coords(wb, sheet, None, src)?;
                    let has_headers = arguments.get(3).and_then(try_i32).unwrap_or(1) != 2;
                    let idx = self.workbooks[wb].sheets[sheet].tables.len();
                    let tname = format!("Table{}", idx + 1);
                    let sname = self.sheet_name(wb, sheet);
                    self.workbooks[wb].sheets[sheet].tables.push(TableSnapshot {
                        name: tname.clone(),
                        r1,
                        c1,
                        r2,
                        c2,
                        has_headers,
                        show_totals: false,
                        filtered_columns: Vec::new(),
                        filtered_rows: Vec::new(),
                        fresh_filter: false,
                    });
                    self.record(
                        wb,
                        HostMutation::AddListObject {
                            sheet: sname,
                            name: tname,
                            r1,
                            c1,
                            r2,
                            c2,
                            has_headers,
                            show_totals: false,
                        },
                    );
                    Ok(Some(self.alloc(Obj::ListObject { wb, sheet, index: idx })?))
                }
                _ => Err(HostError::new(438, format!("ListObjects does not support '{name}'"))),
            },
            Obj::ListObject { wb, sheet, index } => {
                let tbl = self.workbooks[wb].sheets[sheet]
                    .tables
                    .get(index)
                    .cloned()
                    .ok_or_else(|| HostError::new(9, "ListObject index out of range"))?;
                match name {
                    "name" => Ok(Some(Value::Text(tbl.name))),
                    "showtotals" => Ok(Some(Value::Boolean(tbl.show_totals))),
                    "range" => Ok(Some(self.alloc(Obj::Range {
                        wb,
                        sheet,
                        r1: tbl.r1,
                        c1: tbl.c1,
                        r2: tbl.r2,
                        c2: tbl.c2,
                    })?)),
                    "headerrowrange" => Ok(Some(self.alloc(Obj::Range {
                        wb,
                        sheet,
                        r1: tbl.r1,
                        c1: tbl.c1,
                        r2: tbl.r1,
                        c2: tbl.c2,
                    })?)),
                    "databodyrange" => {
                        let dr1 = if tbl.has_headers { tbl.r1 + 1 } else { tbl.r1 };
                        let dr2 = if tbl.show_totals && tbl.r2 > dr1 {
                            tbl.r2 - 1
                        } else {
                            tbl.r2
                        };
                        Ok(Some(self.alloc(Obj::Range {
                            wb,
                            sheet,
                            r1: dr1,
                            c1: tbl.c1,
                            r2: dr2,
                            c2: tbl.c2,
                        })?))
                    }
                    _ => Err(HostError::new(438, format!("ListObject does not support '{name}'"))),
                }
            }
            Obj::ChartObjects { wb, sheet } => match name {
                "count" => Ok(Some(Value::Long(
                    self.workbooks[wb].sheets[sheet].charts.len() as i32,
                ))),
                "item" => self.default_member(object, arguments),
                "add" => {
                    self.ensure_sheet_structure_writable(wb, sheet)?;
                    let left = arguments.first().and_then(try_f64).unwrap_or(50.0);
                    let top = arguments.get(1).and_then(try_f64).unwrap_or(50.0);
                    let width = arguments.get(2).and_then(try_f64).unwrap_or(360.0);
                    let height = arguments.get(3).and_then(try_f64).unwrap_or(216.0);
                    if arguments.len() != 4
                        || [left, top, width, height]
                            .iter()
                            .any(|v| !v.is_finite() || v.abs() > 1e7)
                        || width <= 0.
                        || height <= 0.
                    {
                        return Err(HostError::new(1004, "Invalid chart frame"));
                    }
                    let idx = self.workbooks[wb].sheets[sheet].charts.len();
                    let cname = format!("Chart {}", idx + 1);
                    let sname = self.sheet_name(wb, sheet);
                    self.workbooks[wb].sheets[sheet].charts.push(ChartSnapshot {
                        name: cname.clone(),
                        chart_type: 51, // xlColumnClustered
                        title: None,
                        source_range: None,
                        left,
                        top,
                        width,
                        height,
                    });
                    self.record(
                        wb,
                        HostMutation::AddChart {
                            index: idx,
                            frame: [left, top, width, height],
                            sheet: sname,
                            name: cname,
                            chart_type: 51,
                            title: None,
                            source_range: None,
                        },
                    );
                    Ok(Some(self.alloc(Obj::ChartObject { wb, sheet, index: idx })?))
                }
                _ => Err(HostError::new(438, format!("ChartObjects does not support '{name}'"))),
            },
            Obj::ChartObject { wb, sheet, index } => match name {
                "name" => Ok(Some(Value::Text(
                    self.workbooks[wb].sheets[sheet].charts[index].name.clone(),
                ))),
                "chart" => Ok(Some(self.alloc(Obj::Chart { wb, sheet, index })?)),
                _ => Err(HostError::new(438, format!("ChartObject does not support '{name}'"))),
            },
            Obj::Chart { wb, sheet, index } => match name {
                "charttype" => Ok(Some(Value::Long(
                    self.workbooks[wb].sheets[sheet].charts[index].chart_type,
                ))),
                "hastitle" => Ok(Some(Value::Boolean(
                    self.workbooks[wb].sheets[sheet].charts[index].title.is_some(),
                ))),
                "charttitle" => Ok(Some(self.alloc(Obj::ChartTitle { wb, sheet, index })?)),
                "setsourcedata" => {
                    let src = arguments
                        .first()
                        .ok_or_else(|| HostError::new(449, "SetSourceData requires Source"))?;
                    self.ensure_sheet_structure_writable(wb, sheet)?;
                    let (source, r1, c1, r2, c2) =
                        self.extract_range_coords(wb, sheet, None, src)?;
                    if source != sheet
                        || arguments.len() != 1
                        || u64::from(r2 - r1 + 1) * u64::from(c2 - c1 + 1) > 65536
                    {
                        return Err(HostError::new(1004, "Unsupported chart source"));
                    }

                    let addr = format!(
                        "{}:{}",
                        format_a1(r1, c1, true, true),
                        format_a1(r2, c2, true, true)
                    );
                    let tab = self.sheet_name(wb, sheet);
                    if wb==0 && let Some(HostMutation::AddChart{source_range,..})=self.mutations.iter_mut().rev().find(|m|matches!(m,HostMutation::AddChart{sheet:s,index:i,..} if *s==tab && *i==index)) {
                        *source_range=Some(addr.clone());
                    } else {
                        self.record(wb,HostMutation::ChartSource{sheet:tab,index,range:(r1,c1,r2,c2)});
                    }
                    self.workbooks[wb].sheets[sheet].charts[index].source_range = Some(addr);
                    Ok(Some(Value::Empty))
                }
                _ => Err(HostError::new(438, format!("Chart does not support '{name}'"))),
            },
            Obj::ChartTitle { wb, sheet, index } => match name {
                "text" => Ok(Some(Value::Text(
                    self.workbooks[wb].sheets[sheet].charts[index]
                        .title
                        .clone()
                        .unwrap_or_default(),
                ))),
                _ => Err(HostError::new(438, format!("ChartTitle does not support '{name}'"))),
            },
            Obj::PivotTables { wb, sheet } => match name {
                "count" => Ok(Some(Value::Long(
                    self.workbooks[wb].sheets[sheet].pivots.len() as i32,
                ))),
                "item" => self.default_member(object, arguments),
                _ => Err(HostError::new(438, format!("PivotTables does not support '{name}'"))),
            },
            Obj::PivotCache { wb, sheet, index } => match name {
                "olap" if arguments.is_empty() => Ok(Some(Value::Boolean(self.workbooks[wb].sheets[sheet].pivots[index].cube_fields.is_some()))),
                "refresh" if arguments.is_empty() => {
                    let Value::Object(pivot) = self.alloc(Obj::PivotTable { wb, sheet, index })? else { unreachable!() };
                    self.member(pivot, "refreshtable", &[])?;
                    Ok(Some(Value::Empty))
                }
                _ => Err(HostError::new(438, "Unsupported PivotCache member")),
            },
            Obj::CubeFields { wb, sheet, index } => match name {
                "count" if arguments.is_empty() => Ok(Some(Value::Long(self.cube_fields(wb, sheet, index)?.len() as i32))),
                "item" => self.default_member(object, arguments),
                "parent" => self.alloc(Obj::PivotTable { wb, sheet, index }).map(Some),
                _ => Err(HostError::new(438, "Unsupported CubeFields member")),
            },
            Obj::CubeField { wb, sheet, index, field } => {
                let f = self.cube_fields(wb, sheet, index)?.get(field).ok_or_else(|| HostError::new(1004, "Missing cube field"))?;
                if !arguments.is_empty() { return Err(HostError::new(450, "Unexpected cube field argument")); }
                Ok(Some(match name {
                    "name" => Value::Text(f.name.clone()),
                    "caption" => Value::Text(f.caption.clone()),
                    "cubefieldtype" => Value::Long(f.kind),
                    "orientation" => Value::Long(f.orientation),
                    "parent" => self.alloc(Obj::PivotTable { wb, sheet, index })?,
                    _ => return Err(HostError::new(438, "Unsupported CubeField member")),
                }))
            }
            Obj::PivotTable { wb, sheet, index } => match name {
                "getpivotdata" => {
                    let pivot = &self.workbooks[wb].sheets[sheet].pivots[index];
                    let (row,col) = cube::locate(pivot, arguments)?;
                    self.alloc(Obj::Range { wb, sheet, r1: row, r2: row, c1: col, c2: col }).map(Some)
                }
                "pivotcache" if arguments.is_empty() => self.alloc(Obj::PivotCache { wb, sheet, index }).map(Some),
                "cubefields" => {
                    self.cube_fields(wb, sheet, index)?;
                    let h = self.alloc(Obj::CubeFields { wb, sheet, index })?;
                    if arguments.is_empty() { Ok(Some(h)) } else {
                        let Value::Object(oh) = h else { unreachable!() };
                        self.default_member(oh, arguments)
                    }
                }
                "name" => Ok(Some(Value::Text(
                    self.workbooks[wb].sheets[sheet].pivots[index].name.clone(),
                ))),
                "refreshtable" => {
                    if self.workbooks[wb].sheets[sheet].pivots[index].cube_fields.is_some()
                        && (wb != 0 || !self.workbooks[wb].applied_by_editor) {
                        return Err(HostError::new(1004, "An OLAP refresh needs its data provider"));
                    }
                    let pname = self.workbooks[wb].sheets[sheet].pivots[index].name.clone();
                    let sname = self.sheet_name(wb, sheet);
                    self.ensure_sheet_structure_writable(wb, sheet)?;
                    self.record(
                        wb,
                        HostMutation::RefreshPivot {
                            sheet: sname,
                            name: pname,
                        },
                    );
                    self.preview_pivot(wb,sheet,index)?;
                    self.workbooks[wb].sheets[sheet].pivots[index].refreshed = true;
                    Ok(Some(Value::Boolean(true)))
                }
                "tablerange1" | "tablerange2" | "databodyrange" | "datalabelrange"
                | "rowrange" | "columnrange" | "pagerange" => {
                    if !arguments.is_empty() { return Err(HostError::new(450, "Wrong number of arguments")); }
                    self.pivot_range(wb, sheet, index, name).map(Some)
                }
                _ => Err(HostError::new(438, format!("PivotTable does not support '{name}'"))),
            },
            Obj::Shapes { wb, sheet } => match name {
                "addchart2" | "addchart" => {
                    let offset = usize::from(name == "addchart2");
                    if arguments.len() > offset + 5 || (offset == 1 && arguments.first().and_then(try_i32).is_some_and(|v| v != -1)) {
                        return Err(HostError::new(1004, "Unsupported chart style or layout"));
                    }
                    let kind = match arguments.get(offset) {
                        None | Some(Value::Missing) => 51,
                        Some(v) => value_to_i32(v)?,
                    };
                    // Excel 16.0.20625 AddChart2(-1,xlCombo) creates clustered columns.
                    let kind = if offset==1 && kind == -4152 {51} else {kind};
                    let frame = [50., 50., 360., 216.]
                        .into_iter()
                        .enumerate()
                        .map(|(i, v)| Value::Double(arguments.get(offset + 1 + i).and_then(try_f64).unwrap_or(v)))
                        .collect::<Vec<_>>();
                    let Value::Object(h) = self.alloc(Obj::ChartObjects { wb, sheet })? else {
                        unreachable!()
                    };
                    let mark = self.mutations.len();
                    let Some(Value::Object(co)) = self.member(h, "add", &frame)? else {
                        unreachable!()
                    };
                    let Some(Value::Object(chart)) = self.member(co, "chart", &[])? else {
                        unreachable!()
                    };
                    if let Err(e) = self.set_member(chart, "charttype", &[], Value::Long(kind)) {
                        self.mutations.truncate(mark);
                        self.workbooks[wb].sheets[sheet].charts.pop();
                        return Err(e);
                    }
                    Ok(Some(Value::Object(co)))
                }
                "count" => Ok(Some(Value::Long(
                    self.workbooks[wb].sheets[sheet].shapes.len() as i32,
                ))),
                "item" => self.default_member(object, arguments),
                "addshape" | "addtextbox" => {
                    self.ensure_sheet_structure_writable(wb, sheet)?;
                    let kind = arguments.first().and_then(try_i32).unwrap_or(1);
                    let left = arguments.get(1).and_then(try_f64).unwrap_or(10.0);
                    let top = arguments.get(2).and_then(try_f64).unwrap_or(10.0);
                    let width = arguments.get(3).and_then(try_f64).unwrap_or(120.0);
                    let height = arguments.get(4).and_then(try_f64).unwrap_or(40.0);
                    let idx = self.workbooks[wb].sheets[sheet].shapes.len();
                    let sh_name = format!("Shape {}", idx + 1);
                    let sname = self.sheet_name(wb, sheet);
                    self.workbooks[wb].sheets[sheet].shapes.push(ShapeSnapshot {
                        name: sh_name.clone(),
                        shape_kind: kind,
                        left,
                        top,
                        width,
                        height,
                        text: String::new(),
                    });
                    self.record(
                        wb,
                        HostMutation::AddShape {
                            sheet: sname,
                            name: sh_name,
                            shape_kind: kind,
                            left,
                            top,
                            width,
                            height,
                            text: String::new(),
                        },
                    );
                    Ok(Some(self.alloc(Obj::Shape { wb, sheet, index: idx })?))
                }
                _ => Err(HostError::new(438, format!("Shapes does not support '{name}'"))),
            },
            Obj::Shape { wb, sheet, index } => {
                let sh = self.workbooks[wb].sheets[sheet]
                    .shapes
                    .get(index)
                    .cloned()
                    .ok_or_else(|| HostError::new(9, "Shape index out of range"))?;
                match name {
                    "name" => Ok(Some(Value::Text(sh.name))),
                    "left" => Ok(Some(Value::Double(sh.left))),
                    "top" => Ok(Some(Value::Double(sh.top))),
                    "width" => Ok(Some(Value::Double(sh.width))),
                    "height" => Ok(Some(Value::Double(sh.height))),
                    "textframe" | "textframe2" => {
                        Ok(Some(self.alloc(Obj::TextFrame { wb, sheet, index })?))
                    }
                    "delete" => {
                        self.ensure_sheet_structure_writable(wb, sheet)?;
                        let sname = self.sheet_name(wb, sheet);
                        let removed = self.workbooks[wb].sheets[sheet].shapes.remove(index);
                        self.record(wb, HostMutation::DeleteShape { sheet: sname, name: removed.name });
                        Ok(Some(Value::Empty))
                    }
                    _ => Err(HostError::new(438, format!("Shape does not support '{name}'"))),
                }
            }
            Obj::TextFrame { wb, sheet, index } => match name {
                "characters" | "textrange" => {
                    Ok(Some(self.alloc(Obj::ShapeCharacters { wb, sheet, index })?))
                }
                _ => Err(HostError::new(438, format!("TextFrame does not support '{name}'"))),
            },
            Obj::ShapeCharacters { wb, sheet, index } => match name {
                "text" => Ok(Some(Value::Text(
                    self.workbooks[wb].sheets[sheet].shapes[index].text.clone(),
                ))),
                _ => Err(HostError::new(438, format!("ShapeCharacters does not support '{name}'"))),
            },
            Obj::PageSetup { wb, sheet } => {
                let ps = &self.workbooks[wb].sheets[sheet].page_setup;
                match name {
                    "orientation" => Ok(Some(Value::Long(ps.orientation))),
                    "papersize" => Ok(Some(Value::Long(ps.paper_size))),
                    "fittopageswide" => Ok(Some(match ps.fit_wide {
                        Some(v) => Value::Long(v),
                        None => Value::Boolean(false),
                    })),
                    "fittopagestall" => Ok(Some(match ps.fit_tall {
                        Some(v) => Value::Long(v),
                        None => Value::Boolean(false),
                    })),
                    "printarea" => Ok(Some(Value::Text(ps.print_area.clone()))),
                    "centerheader" => Ok(Some(Value::Text(ps.center_header.clone()))),
                    "centerfooter" => Ok(Some(Value::Text(ps.center_footer.clone()))),
                    "leftmargin" => Ok(Some(Value::Double(ps.left_margin))),
                    "rightmargin" => Ok(Some(Value::Double(ps.right_margin))),
                    "topmargin" => Ok(Some(Value::Double(ps.top_margin))),
                    "bottommargin" => Ok(Some(Value::Double(ps.bottom_margin))),
                    _ => Err(HostError::new(438, format!("PageSetup does not support '{name}'"))),
                }
            }
            Obj::Names { wb, sheet } => match name {
                "count" => Ok(Some(Value::Long(self.workbooks[wb].defined_names.len() as i32))),
                "item" => self.default_member(object, arguments),
                "add" => {
                    if self.workbooks[wb].read_only {
                        return Err(HostError::new(1004, "Workbook is read-only"));
                    }
                    let dname = arguments
                        .first()
                        .map(|v| v.text())
                        .ok_or_else(|| HostError::new(449, "Names.Add requires Name"))?;
                    if (2..NAMES_ADD_R1C1).any(|i| arguments.get(i).is_some_and(|v| !matches!(v, Value::Missing))) {
                        return Err(HostError::new(450, "Names.Add takes Name, RefersTo and RefersToR1C1 only"));
                    }
                    let given = |i: usize| arguments.get(i).filter(|v| !matches!(v, Value::Missing)).map(Value::text);
                    let refers = match (given(1), given(NAMES_ADD_R1C1)) {
                        (Some(refers), _) => refers,
                        (None, Some(r1c1)) => name_from_r1c1(&r1c1)?,
                        (None, None) => return Err(HostError::new(449, "Names.Add requires RefersTo")),
                    };
                    let scope_sheet = sheet.map(|si| self.sheet_name(wb, si));
                    let idx = self.define_name(wb, DefinedNameSnapshot { name: dname, refers_to: refers, scope_sheet });
                    Ok(Some(self.alloc(Obj::Name { wb, index: idx })?))
                }
                _ => Err(HostError::new(438, format!("Names does not support '{name}'"))),
            },
            Obj::Name { wb, index } => {
                let dn = self.workbooks[wb]
                    .defined_names
                    .get(index)
                    .cloned()
                    .map(|d| self.name_seen(wb, d))
                    .ok_or_else(|| HostError::new(9, "DefinedName index out of range"))?;
                match name {
                    "name" => Ok(Some(Value::Text(dn.name))),
                    "refersto" | "value" => Ok(Some(Value::Text(dn.refers_to))),
                    "referstorange" => Ok(Some(self.resolve_range(
                        wb,
                        self.workbooks[wb].active_sheet,
                        None,
                        &[Value::Text(dn.refers_to)],
                    )?)),
                    "delete" => {
                        let removed = self.workbooks[wb].defined_names.remove(index);
                        // The names after it move: what the macro holds of them follows.
                        for obj in &mut self.objects {
                            match obj {
                                Obj::Name { wb: of, index: i } if *of == wb && *i == index => *obj = Obj::Deleted,
                                Obj::Name { wb: of, index: i } if *of == wb && *i > index => *i -= 1,
                                _ => {}
                            }
                        }
                        self.record(wb, HostMutation::DeleteDefinedName { name: removed.name, scope_sheet: removed.scope_sheet });
                        Ok(Some(Value::Empty))
                    }
                    _ => Err(HostError::new(438, format!("Name does not support '{name}'"))),
                }
            }
            Obj::Comment { wb, sheet, row, col, threaded } => match name {
                "text" => {
                    if let Some(new_text) = arguments.first().filter(|v| !matches!(v, Value::Missing)) {
                        self.ensure_writable(wb, sheet, row, col, row, col)?;
                        let txt = new_text.text();
                        let sname = self.sheet_name(wb, sheet);
                        let cell = get_or_insert_cell_mut(&mut self.workbooks[wb].sheets[sheet], row, col);
                        if threaded {
                            cell.threaded_comment = Some(txt.clone());
                        } else {
                            cell.comment = Some(txt.clone());
                        }
                        self.record(
                            wb,
                            HostMutation::SetComment {
                                sheet: sname,
                                row,
                                col,
                                text: Some(txt.clone()),
                                threaded,
                            },
                        );
                        return Ok(Some(Value::Text(txt)));
                    }
                    let txt = self.workbooks[wb].sheets[sheet]
                        .cells
                        .iter()
                        .find(|c| c.row == row && c.col == col)
                        .and_then(|c| {
                            if threaded {
                                c.threaded_comment.clone()
                            } else {
                                c.comment.clone()
                            }
                        })
                        .unwrap_or_default();
                    Ok(Some(Value::Text(txt)))
                }
                "delete" => {
                    self.ensure_writable(wb, sheet, row, col, row, col)?;
                    let sname = self.sheet_name(wb, sheet);
                    if let Some(cell) = find_cell_mut(&mut self.workbooks[wb].sheets[sheet], row, col) {
                        if threaded {
                            cell.threaded_comment = None;
                        } else {
                            cell.comment = None;
                        }
                    }
                    self.record(
                        wb,
                        HostMutation::SetComment {
                            sheet: sname,
                            row,
                            col,
                            text: None,
                            threaded,
                        },
                    );
                    Ok(Some(Value::Empty))
                }
                _ => Err(HostError::new(438, format!("Comment does not support '{name}'"))),
            },
            Obj::WorksheetFunction => Ok(Some(self.eval_worksheet_function(name, arguments)?)),
            Obj::Deleted => Ok(None),
        }
    }

    fn set_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if self.sandbox_objects.set_member(object, name, value.clone())? {
            return Ok(());
        }
        if self.msxml_objects.set_member(object, name, value.clone())? {
            return Ok(());
        }
        if self.array_lists.contains_handle(object) {
            let _ = self.array_lists.set_member(object, name, arguments, value)?;
            return Ok(());
        }
        let Some(obj) = self.get_obj(object) else {
            return Err(HostError::new(438, "Unknown host object"));
        };
        self.check_call(&obj, name, true, true)?;
        if let Obj::Query(i) = obj
            && name == "formula"
        {
            return self.edit_query(i, self.workbooks[0].queries[i].0.clone(), Some(value.text()), "formula");
        }
        match obj {
            Obj::Application => match name {
                "screenupdating" => {
                    self.screen_updating = value_truthy(&value);
                    Ok(())
                }
                "displayalerts" => {
                    self.display_alerts = value_truthy(&value);
                    Ok(())
                }
                "enableevents" => {
                    self.enable_events = value_truthy(&value);
                    Ok(())
                }
                "calculation" => {
                    self.calculation = value_to_i32(&value)?;
                    Ok(())
                }
                "statusbar" => {
                    self.status_bar = value.text();
                    Ok(())
                }
                "cutcopymode" => {
                    if !value_truthy(&value) {
                        self.clipboard = None;
                    }
                    Ok(())
                }
                _ => Err(HostError::new(438, format!("Application.{name} is not writable"))),
            },
            Obj::Worksheet { wb, sheet } => match name {
                "name" => {
                    self.ensure_sheet_structure_writable(wb, sheet)?;
                    let new_name = value.text();
                    if new_name.trim().is_empty() {
                        return Err(HostError::new(1004, "Worksheet name cannot be empty"));
                    }
                    if self.workbooks[wb].sheets.iter().enumerate().any(|(i, s)| i != sheet && s.name.eq_ignore_ascii_case(&new_name)) {
                        return Err(HostError::new(1004, format!("The name '{new_name}' is already taken by another sheet")));
                    }
                    let old_name = self.sheet_name(wb, sheet);
                    // The formulas and the names follow the sheet, as in the editor.
                    let book = &mut self.workbooks[wb];
                    let names: Vec<String> = book.sheets.iter().map(|s| s.name.clone()).collect();
                    let formulas = book.sheets.iter_mut().flat_map(|s| s.cells.iter_mut().filter_map(|c| c.formula.as_mut()));
                    for f in formulas.chain(book.defined_names.iter_mut().map(|n| &mut n.refers_to)) {
                        *f = format!("={}", formula::rename_sheet_in(f.strip_prefix('=').unwrap_or(f), &names, &old_name, &new_name));
                    }
                    for scope in book.defined_names.iter_mut().filter_map(|n| n.scope_sheet.as_mut()).filter(|s| **s == old_name) {
                        scope.clone_from(&new_name);
                    }
                    self.workbooks[wb].sheets[sheet].name = new_name.clone();
                    self.record(wb, HostMutation::RenameSheet { old_name, new_name });
                    Ok(())
                }
                "visible" => {
                    let visible = match value {
                        Value::Boolean(true) => -1,
                        Value::Boolean(false) => 0,
                        _ => value_to_i32(&value)?,
                    };
                    let book = &self.workbooks[wb];
                    let target = &book.sheets[sheet];
                    if visible == target.visible { return Ok(()); }
                    if book.read_only || target.other || target.unread || target.protected
                        || !matches!(visible, -1 | 0 | 2) || (book.applied_by_editor && visible == 2)
                    {
                        return Err(HostError::new(1004, "Cannot change this worksheet's visibility"));
                    }
                    let next = if visible != -1 && target.visible == -1 {
                        let shown = |&index: &usize| {
                            let s = &book.sheets[index];
                            !s.other && !s.unread && s.visible == -1
                        };
                        let other = (sheet + 1..book.sheets.len()).find(shown)
                            .or_else(|| (0..sheet).rev().find(shown))
                            .ok_or_else(|| HostError::new(1004, "At least one worksheet must remain visible"))?;
                        (book.active_sheet == sheet).then_some(other)
                    } else {
                        None
                    };
                    if book.applied_by_editor && target.visible != -1 && visible != -1 {
                        return Err(HostError::new(1004, "Changing a hidden sheet's visibility level is not supported"));
                    }
                    self.record(wb, HostMutation::SetSheetHidden { sheet: self.sheet_name(wb, sheet), hidden: visible != -1 });
                    self.workbooks[wb].sheets[sheet].visible = visible;
                    if let Some(index) = next {
                        self.workbooks[wb].active_sheet = index;
                        self.record(wb, HostMutation::SetActiveSheet { sheet: self.sheet_name(wb, index), selection: None });
                    }
                    Ok(())
                }
                _ => Err(HostError::new(438, format!("Worksheet.{name} is not writable"))),
            },
            Obj::Multi{wb,sheet,parts,collection}=>{
                let parts:Vec<_>=parts.iter().map(|a|RangeRect{wb,sheet,..*a}).collect();
                if collection {return Err(HostError::new(438,"Read-only Areas"))}
                self.multi_set(&parts,name,value)
            }
            Obj::Range { wb, sheet, r1, c1, r2, c2 } => {
                self.set_range_member(RangeRect { wb, sheet, r1, c1, r2, c2 }, name, value)
            }
            Obj::Font { wb, sheet, r1, c1, r2, c2 } => {
                self.ensure_writable(wb, sheet, r1, c1, r2, c2)?;
                let sname = self.sheet_name(wb, sheet);
                for r in r1..=r2 {
                    for c in c1..=c2 {
                        let cell =
                            get_or_insert_cell_mut(&mut self.workbooks[wb].sheets[sheet], r, c);
                        let (mut bold, mut italic, mut fname, mut fsize, mut fcolor) =
                            (None, None, None, None, None);
                        match name {
                            "bold" => {
                                let b = value_truthy(&value);
                                cell.bold = Some(b);
                                bold = Some(b);
                            }
                            "italic" => {
                                let b = value_truthy(&value);
                                cell.italic = Some(b);
                                italic = Some(b);
                            }
                            "name" => {
                                let s = value.text();
                                cell.font_name = Some(s.clone());
                                fname = Some(s);
                            }
                            "size" => {
                                let sz = try_f64(&value)
                                    .ok_or_else(|| HostError::new(13, "Font.Size must be numeric"))?;
                                cell.font_size = Some(sz);
                                fsize = Some(sz);
                            }
                            "color" => {
                                let rgb = ole_color_to_rgb(value_to_i32(&value)? as u32);
                                cell.font_color = Some(rgb);
                                fcolor = Some(rgb);
                            }
                            _ => return Err(HostError::new(438, format!("Font.{name} is not writable"))),
                        }
                        self.record(
                            wb,
                            HostMutation::SetCellStyle {
                                sheet: sname.clone(),
                                row: r,
                                col: c,
                                bold,
                                italic,
                                font_name: fname,
                                font_size: fsize,
                                font_color: fcolor,
                                fill_color: None,
                                number_format: None,
                                border_style: None,
                            },
                        );
                    }
                }
                Ok(())
            }
            Obj::Interior { wb, sheet, r1, c1, r2, c2 } => {
                self.ensure_writable(wb, sheet, r1, c1, r2, c2)?;
                let sname = self.sheet_name(wb, sheet);
                let rgb = match name {
                    "color" => Some(ole_color_to_rgb(value_to_i32(&value)? as u32)),
                    "colorindex" => {
                        let idx = value_to_i32(&value)?;
                        if idx == -4142 { None } else { Some(color_index_to_rgb(idx)) }
                    }
                    _ => return Err(HostError::new(438, format!("Interior.{name} is not writable"))),
                };
                for r in r1..=r2 {
                    for c in c1..=c2 {
                        let cell =
                            get_or_insert_cell_mut(&mut self.workbooks[wb].sheets[sheet], r, c);
                        cell.fill_color = rgb;
                        self.record(
                            wb,
                            HostMutation::SetCellStyle {
                                sheet: sname.clone(),
                                row: r,
                                col: c,
                                bold: None,
                                italic: None,
                                font_name: None,
                                font_size: None,
                                font_color: None,
                                fill_color: rgb,
                                number_format: None,
                                border_style: None,
                            },
                        );
                    }
                }
                Ok(())
            }
            Obj::Borders { wb, sheet, r1, c1, r2, c2 } => {
                self.ensure_writable(wb, sheet, r1, c1, r2, c2)?;
                if name != "linestyle" {
                    return Ok(());
                }
                let style = value_to_i32(&value)?;
                let sname = self.sheet_name(wb, sheet);
                for r in r1..=r2 {
                    for c in c1..=c2 {
                        let cell =
                            get_or_insert_cell_mut(&mut self.workbooks[wb].sheets[sheet], r, c);
                        cell.border_style = Some(style);
                        self.record(
                            wb,
                            HostMutation::SetCellStyle {
                                sheet: sname.clone(),
                                row: r,
                                col: c,
                                bold: None,
                                italic: None,
                                font_name: None,
                                font_size: None,
                                font_color: None,
                                fill_color: None,
                                number_format: None,
                                border_style: Some(style),
                            },
                        );
                    }
                }
                Ok(())
            }
            Obj::Characters { wb, sheet, row, col, start, len } => {
                if name != "text" {
                    return Err(HostError::new(438, format!("Characters.{name} is not writable")));
                }
                self.ensure_writable(wb, sheet, row, col, row, col)?;
                if self.has_formula(wb, sheet, (row, col, row, col)) {
                    return Err(HostError::new(1004, "Characters.Text cannot be set in a cell with a formula"));
                }
                let full = json_to_vba(&self.get_cell_val(wb, sheet, row, col)).text();
                let chars: Vec<char> = full.chars().collect();
                let s_idx = start.saturating_sub(1).min(chars.len());
                let e_idx = match len {
                    Some(l) => (s_idx + l).min(chars.len()),
                    None => chars.len(),
                };
                let mut rebuilt = String::new();
                for &ch in &chars[..s_idx] {
                    rebuilt.push(ch);
                }
                rebuilt.push_str(&value.text());
                for &ch in &chars[e_idx..] {
                    rebuilt.push(ch);
                }
                self.set_cell_value_internal(wb, sheet, row, col, CellValJson::Text(rebuilt));
                Ok(())
            }
            Obj::ListObject { wb, sheet, index } => match name {
                "name" => {
                    self.workbooks[wb].sheets[sheet].tables[index].name = value.text();
                    Ok(())
                }
                "showtotals" => {
                    self.workbooks[wb].sheets[sheet].tables[index].show_totals = value_truthy(&value);
                    Ok(())
                }
                _ => Err(HostError::new(438, format!("ListObject.{name} is not writable"))),
            },
            Obj::Chart { wb, sheet, index } => match name {
                "charttype" => {
                    self.ensure_sheet_structure_writable(wb, sheet)?;
                    let kind = value_to_i32(&value)?;
                    let added = self.mutations.iter().any(|m| matches!(m, HostMutation::AddChart { sheet: s, index: i, .. } if *i == index && *s == self.sheet_name(wb, sheet)));
                    let supported = if added {
                        matches!(kind, -4169 | -4151 | -4120 | -4102..=-4100 | -4098 | 1 | 4 | 5 | 15 | 51..=115 | 117..=123 | 140)
                    } else {
                        matches!(kind, 51..=53 | 57..=59 | 4 | 5 | 1 | 76 | -4120 | -4169 | 72 | 15)
                    };
                    if !supported {
                        return Err(HostError::new(1004, "Unsupported chart type"));
                    }
                    self.workbooks[wb].sheets[sheet].charts[index].chart_type = kind;
                    let tab = self.sheet_name(wb, sheet);
                    if wb==0 && let Some(HostMutation::AddChart{chart_type,..})=self.mutations.iter_mut().rev().find(|m|matches!(m,HostMutation::AddChart{sheet:s,index:i,..} if *s==tab && *i==index)) {
                        *chart_type=kind;
                    } else {
                        self.record(wb,HostMutation::ChartKind{sheet:tab,index,kind});
                    }
                    Ok(())
                }
                "hastitle" => {
                    self.ensure_sheet_structure_writable(wb, sheet)?;
                    if value_truthy(&value) {
                        let ch = &mut self.workbooks[wb].sheets[sheet].charts[index];
                        if ch.title.is_none() {
                            ch.title = Some("Chart Title".to_owned());
                        }
                    } else {
                        self.workbooks[wb].sheets[sheet].charts[index].title = None;
                    }
                    self.record(
                        wb,
                        HostMutation::ChartTitle {
                            sheet: self.sheet_name(wb, sheet),
                            index,
                            title: self.workbooks[wb].sheets[sheet].charts[index].title.clone(),
                        },
                    );
                    Ok(())
                }
                _ => Err(HostError::new(438, format!("Chart.{name} is not writable"))),
            },
            Obj::ChartTitle { wb, sheet, index } => {
                if name == "text" {
                    self.ensure_sheet_structure_writable(wb, sheet)?;
                    self.workbooks[wb].sheets[sheet].charts[index].title = Some(value.text());
                    self.record(
                        wb,
                        HostMutation::ChartTitle {
                            sheet: self.sheet_name(wb, sheet),
                            index,
                            title: Some(value.text()),
                        },
                    );
                    return Ok(());
                }
                Err(HostError::new(438, format!("ChartTitle.{name} is not writable")))
            }
            Obj::Shape { wb, sheet, index } => {
                let sh = &mut self.workbooks[wb].sheets[sheet].shapes[index];
                match name {
                    "name" => sh.name = value.text(),
                    "left" => sh.left = try_f64(&value).unwrap_or(sh.left),
                    "top" => sh.top = try_f64(&value).unwrap_or(sh.top),
                    "width" => sh.width = try_f64(&value).unwrap_or(sh.width),
                    "height" => sh.height = try_f64(&value).unwrap_or(sh.height),
                    _ => return Err(HostError::new(438, format!("Shape.{name} is not writable"))),
                }
                Ok(())
            }
            Obj::ShapeCharacters { wb, sheet, index } => {
                if name == "text" {
                    self.workbooks[wb].sheets[sheet].shapes[index].text = value.text();
                    return Ok(());
                }
                Err(HostError::new(438, format!("ShapeCharacters.{name} is not writable")))
            }
            Obj::Name { wb, index } => {
                if self.workbooks[wb].read_only {
                    return Err(HostError::new(1004, "Workbook is read-only"));
                }
                let Some(mut entry) = self.workbooks[wb].defined_names.get(index).cloned() else {
                    return Err(HostError::new(9, "DefinedName index out of range"));
                };
                entry.refers_to = match name {
                    "refersto" | "value" => value.text(),
                    "referstor1c1" => name_from_r1c1(&value.text())?,
                    _ => return Err(HostError::new(438, format!("Name does not support setting '{name}'"))),
                };
                self.define_name(wb, entry);
                Ok(())
            }
            Obj::PageSetup { wb, sheet } => {
                self.ensure_sheet_structure_writable(wb, sheet)?;
                let ps = &mut self.workbooks[wb].sheets[sheet].page_setup;
                match name {
                    "orientation" => ps.orientation = value_to_i32(&value)?,
                    "papersize" => ps.paper_size = value_to_i32(&value)?,
                    "fittopageswide" => {
                        ps.fit_wide = if matches!(value, Value::Boolean(false)) {
                            None
                        } else {
                            Some(value_to_i32(&value)?)
                        };
                    }
                    "fittopagestall" => {
                        ps.fit_tall = if matches!(value, Value::Boolean(false)) {
                            None
                        } else {
                            Some(value_to_i32(&value)?)
                        };
                    }
                    "printarea" => ps.print_area = value.text(),
                    "centerheader" => ps.center_header = value.text(),
                    "centerfooter" => ps.center_footer = value.text(),
                    "leftmargin" => ps.left_margin = try_f64(&value).unwrap_or(ps.left_margin),
                    "rightmargin" => ps.right_margin = try_f64(&value).unwrap_or(ps.right_margin),
                    "topmargin" => ps.top_margin = try_f64(&value).unwrap_or(ps.top_margin),
                    "bottommargin" => ps.bottom_margin = try_f64(&value).unwrap_or(ps.bottom_margin),
                    _ => return Err(HostError::new(438, format!("PageSetup.{name} is not writable"))),
                }
                let setup_clone = self.workbooks[wb].sheets[sheet].page_setup.clone();
                let sname = self.sheet_name(wb, sheet);
                self.record(
                    wb,
                    HostMutation::SetPageSetup {
                        sheet: sname,
                        setup: setup_clone,
                    },
                );
                Ok(())
            }
            _ => Err(HostError::new(
                438,
                format!("Object does not support writable property '{name}'"),
            )),
        }
    }

    fn default_member(
        &mut self,
        object: ObjectHandle,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if matches!(
            self.sandbox_objects.object_type(object),
            Some("Field" | "Fields" | "Recordset" | "Parameter" | "Parameters")
        ) {
            return self.sandbox_objects.member(
                &self.sandbox_config,
                &self.host_vtable,
                object,
                "",
                arguments,
            );
        }
        if let Some(res) = self.msxml_objects.member(object, "", arguments)? {
            return Ok(Some(res));
        }
        if self.array_lists.contains_handle(object) {
            return self.array_lists.default_member(object, arguments);
        }
        let Some(obj) = self.get_obj(object) else {
            return Ok(None);
        };
        self.check_call(&obj, "", false, false)?;
        match obj {
            Obj::Queries => self.query_item(arguments),
            Obj::Workbooks => {
                let Some(arg) = arguments.first() else {
                    return Err(HostError::new(450, "Workbooks requires an index or name"));
                };
                let open: Vec<usize> = (0..self.workbooks.len()).filter(|i| !self.closed.contains(i)).collect();
                let idx = match arg {
                    Value::Text(name) => open
                        .iter()
                        .copied()
                        .find(|&i| self.workbooks[i].name.eq_ignore_ascii_case(name))
                        .ok_or_else(|| HostError::new(9, format!("Workbook '{name}' not found")))?,
                    _ => {
                        let i = value_to_i32(arg)?;
                        if i < 1 || (i as usize) > open.len() {
                            return Err(HostError::new(9, "Workbook index out of range"));
                        }
                        open[(i - 1) as usize]
                    }
                };
                Ok(Some(self.alloc(Obj::Workbook(idx))?))
            }
            Obj::Worksheets { wb, all } => {
                let Some(arg) = arguments.first() else {
                    return Err(HostError::new(450, "Worksheets requires an index or name"));
                };
                let si = self.resolve_sheet_index(wb, all, arg)?;
                Ok(Some(self.alloc(Obj::Worksheet { wb, sheet: si })?))
            }
            Obj::Multi{wb,sheet,parts,collection}=>{
                let parts:Vec<_>=parts.iter().map(|a|RangeRect{wb,sheet,..*a}).collect();
                self.multi_member(&parts,collection,"item",arguments)
            }
            Obj::Range { wb, sheet, r1, c1, r2, c2 } => {
                if arguments.is_empty() {
                    self.range_member(RangeRect { wb, sheet, r1, c1, r2, c2 }, "value", &[])
                } else {
                    Ok(Some(self.resolve_cells(
                        wb,
                        sheet,
                        (r1, c1),
                        Some(c2 - c1 + 1),
                        arguments,
                    )?))
                }
            }
            Obj::ListObjects { wb, sheet } => {
                let Some(arg) = arguments.first() else {
                    return Err(HostError::new(450, "ListObjects requires an index or name"));
                };
                let tables = &self.workbooks[wb].sheets[sheet].tables;
                let idx = match arg {
                    Value::Text(n) => tables
                        .iter()
                        .position(|t| t.name.eq_ignore_ascii_case(n))
                        .ok_or_else(|| HostError::new(9, format!("ListObject '{n}' not found")))?,
                    _ => {
                        let i = value_to_i32(arg)?;
                        if i < 1 || (i as usize) > tables.len() {
                            return Err(HostError::new(9, "ListObject index out of range"));
                        }
                        (i - 1) as usize
                    }
                };
                Ok(Some(self.alloc(Obj::ListObject { wb, sheet, index: idx })?))
            }
            Obj::ChartObjects { wb, sheet } => {
                let Some(arg) = arguments.first() else {
                    return Err(HostError::new(450, "ChartObjects requires an index or name"));
                };
                let charts = &self.workbooks[wb].sheets[sheet].charts;
                let idx = match arg {
                    Value::Text(n) => charts
                        .iter()
                        .position(|c| c.name.eq_ignore_ascii_case(n))
                        .ok_or_else(|| HostError::new(9, format!("ChartObject '{n}' not found")))?,
                    _ => {
                        let i = value_to_i32(arg)?;
                        if i < 1 || (i as usize) > charts.len() {
                            return Err(HostError::new(9, "ChartObject index out of range"));
                        }
                        (i - 1) as usize
                    }
                };
                Ok(Some(self.alloc(Obj::ChartObject { wb, sheet, index: idx })?))
            }
            Obj::CubeFields { wb, sheet, index } => {
                let [arg] = arguments else { return Err(HostError::new(450, "Expected a cube field name or index")); };
                let fields = self.cube_fields(wb, sheet, index)?;
                let field = match arg {
                    Value::Text(n) => fields.iter().position(|f| f.name.eq_ignore_ascii_case(n)),
                    _ => usize::try_from(value_to_i32(arg)?).ok().and_then(|i| i.checked_sub(1)).filter(|&i| i < fields.len()),
                }.ok_or_else(|| HostError::new(1004, "Unknown cube field"))?;
                self.alloc(Obj::CubeField { wb, sheet, index, field }).map(Some)
            }
            Obj::PivotTables { wb, sheet } => {
                let Some(arg) = arguments.first() else {
                    return Err(HostError::new(450, "PivotTables requires an index or name"));
                };
                let pivots = &self.workbooks[wb].sheets[sheet].pivots;
                let idx = match arg {
                    Value::Text(n) => pivots
                        .iter()
                        .position(|p| p.name.eq_ignore_ascii_case(n))
                        .ok_or_else(|| HostError::new(9, format!("PivotTable '{n}' not found")))?,
                    _ => {
                        let i = value_to_i32(arg)?;
                        if i < 1 || (i as usize) > pivots.len() {
                            return Err(HostError::new(9, "PivotTable index out of range"));
                        }
                        (i - 1) as usize
                    }
                };
                Ok(Some(self.alloc(Obj::PivotTable { wb, sheet, index: idx })?))
            }
            Obj::Shapes { wb, sheet } => {
                let Some(arg) = arguments.first() else {
                    return Err(HostError::new(450, "Shapes requires an index or name"));
                };
                let shapes = &self.workbooks[wb].sheets[sheet].shapes;
                let idx = match arg {
                    Value::Text(n) => shapes
                        .iter()
                        .position(|s| s.name.eq_ignore_ascii_case(n))
                        .ok_or_else(|| HostError::new(9, format!("Shape '{n}' not found")))?,
                    _ => {
                        let i = value_to_i32(arg)?;
                        if i < 1 || (i as usize) > shapes.len() {
                            return Err(HostError::new(9, "Shape index out of range"));
                        }
                        (i - 1) as usize
                    }
                };
                Ok(Some(self.alloc(Obj::Shape { wb, sheet, index: idx })?))
            }
            Obj::Names { wb, sheet } => {
                let own = sheet.map(|si| self.sheet_name(wb, si));
                let Some(arg) = arguments.first() else {
                    return Err(HostError::new(450, "Names requires an index or name"));
                };
                let names = &self.workbooks[wb].defined_names;
                let idx = match arg {
                    // (Of a sheet's names, its own one before the workbook's of the same name.)
                    Value::Text(n) => names
                        .iter()
                        .position(|d| own.is_some() && d.scope_sheet == own && d.name.eq_ignore_ascii_case(n))
                        .or_else(|| names.iter().position(|d| d.name.eq_ignore_ascii_case(n)))
                        .ok_or_else(|| HostError::new(9, format!("Name '{n}' not found")))?,
                    _ => {
                        let i = value_to_i32(arg)?;
                        if i < 1 || (i as usize) > names.len() {
                            return Err(HostError::new(9, "Name index out of range"));
                        }
                        (i - 1) as usize
                    }
                };
                Ok(Some(self.alloc(Obj::Name { wb, index: idx })?))
            }
            _ => Ok(None),
        }
    }

    fn set_default_member(
        &mut self,
        object: ObjectHandle,
        arguments: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if self.array_lists.contains_handle(object) {
            let _ = self.array_lists.set_default_member(object, arguments, value)?;
            return Ok(());
        }
        let Some(obj) = self.get_obj(object) else {
            return Err(HostError::new(438, "Object has no writable default member"));
        };
        self.check_call(&obj, "", true, true)?;
        if let Obj::Multi{wb,sheet,parts,collection:false}= &obj && arguments.is_empty() {
            let parts:Vec<_>=parts.iter().map(|a|RangeRect{wb:*wb,sheet:*sheet,..*a}).collect();
            return self.multi_set(&parts,"value",value);
        }
        if let Obj::Range { wb, sheet, r1, c1, r2, c2 } = obj {
            if arguments.is_empty() {
                return self.set_range_member(RangeRect { wb, sheet, r1, c1, r2, c2 }, "value", value);
            }
            let target = self.resolve_cells(wb, sheet, (r1, c1), Some(c2 - c1 + 1), arguments)?;
            if let Value::Object(th) = target
                && let Some(Obj::Range { r1: tr1, c1: tc1, r2: tr2, c2: tc2, .. }) = self.get_obj(th) {
                    return self.set_range_member(
                        RangeRect { wb, sheet, r1: tr1, c1: tc1, r2: tr2, c2: tc2 },
                        "value",
                        value,
                    );
                }
        }
        Err(HostError::new(438, "Object has no writable default member"))
    }

    fn collection_items(&mut self, object: ObjectHandle) -> Result<Option<Vec<Value>>, HostError> {
        if let Some(items) = self.msxml_objects.iterate(object)? {
            return Ok(Some(items));
        }
        if let Some(items) = self.array_lists.collection_items(object) {
            return Ok(Some(items));
        }
        let Some(obj) = self.get_obj(object) else {
            return Ok(None);
        };
        self.check_call(&obj, "", false, false)?;
        match obj {
            Obj::CubeFields { wb, sheet, index } => {
                let n = self.cube_fields(wb, sheet, index)?.len();
                (0..n).map(|field| self.alloc(Obj::CubeField { wb, sheet, index, field })).collect::<Result<Vec<_>, _>>().map(Some)
            }
            Obj::Worksheets { wb, all } => {
                let n = self.workbooks[wb].sheets.len();
                let mut items = Vec::with_capacity(n);
                for si in (0..n).filter(|&i| all || !self.workbooks[wb].sheets[i].other).collect::<Vec<_>>() {
                    items.push(self.alloc(Obj::Worksheet { wb, sheet: si })?);
                }
                Ok(Some(items))
            }
            Obj::Multi{wb,sheet,parts,collection}=>{
                let parts:Vec<_>=parts.iter().map(|a|RangeRect{wb,sheet,..*a}).collect();
                self.multi_items(&parts,collection)
            }
            Obj::Range { wb, sheet, r1, c1, r2, c2 } => {
                let count = (r2 - r1 + 1) as usize * (c2 - c1 + 1) as usize;
                if count > 16_384 {
                    return Err(HostError::new(7, "For Each over Range exceeds limit"));
                }
                let mut items = Vec::with_capacity(count);
                for r in r1..=r2 {
                    for c in c1..=c2 {
                        items.push(self.alloc(Obj::Range { wb, sheet, r1: r, c1: c, r2: r, c2: c })?);
                    }
                }
                Ok(Some(items))
            }
            _ => Ok(None),
        }
    }

    /// The cells of a range are taken by their number in the range as it is then: rows deleted on the way make it shorter, and the cell that moved into the
    /// place of the one before is passed over (Excel, measured: 1 to 6, 2 and 3 deleted when met: 1, 2, 4, 5, 6).
    fn collection_item_is_next(&mut self, object: ObjectHandle, index: usize, item: &Value) -> Result<bool, HostError> {
        let place = match self.get_obj(object) {
            Some(Obj::Range { wb, sheet, r1, c1, r2, c2 }) => {
                let columns = c2 - c1 + 1;
                let (row, col) = (r1 + index as u32 / columns, c1 + index as u32 % columns);
                (row <= r2).then_some(Obj::Range { wb, sheet, r1: row, c1: col, r2: row, c2: col })
            }
            Some(Obj::Deleted) => None,
            _ => return Ok(true),
        };
        let Some(place) = place else { return Ok(false) };
        if let Value::Object(h) = item
            && let Some(held) = usize::try_from(h.0).ok().and_then(|n| self.objects.get_mut(n.checked_sub(1)?))
        {
            *held = place;
        }
        Ok(true)
    }
}

/// Whether the range `Range.Insert` or `Delete` (`method`) is for is whole rows (true) or whole columns (false). A part of them is refused: Excel shifts the
/// cells beside it only, which is not done here yet, and moving the whole rows or columns would take cells outside the range (#252).
fn whole_rows(method: &str, (r1, c1, r2, c2): (u32, u32, u32, u32)) -> Result<bool, HostError> {
    if c1 == 0 && c2 >= 16_383 {
        Ok(true)
    } else if r1 == 0 && r2 >= 1_048_575 {
        Ok(false)
    } else {
        Err(HostError::new(1004, format!("Range.{method} is not supported yet for a part of rows or columns; use EntireRow.{method} or EntireColumn.{method}")))
    }
}

fn value_to_i32(v: &Value) -> Result<i32, HostError> {
    try_i32(v).ok_or_else(|| HostError::new(13, "Type mismatch: expected integer"))
}

fn try_i32(v: &Value) -> Option<i32> {
    match v {
        Value::Byte(n) => Some(i32::from(*n)),
        Value::Integer(n) => Some(i32::from(*n)),
        Value::Long(n) => Some(*n),
        Value::LongLong(n) => i32::try_from(*n).ok(),
        Value::Single(f) => Some(f.round() as i32),
        Value::Double(f) => Some(f.round() as i32),
        Value::Boolean(b) => Some(if *b { -1 } else { 0 }),
        Value::Text(s) => s.trim().parse::<i32>().ok(),
        _ => None,
    }
}

fn try_f64(v: &Value) -> Option<f64> {
    match v {
        Value::Byte(n) => Some(f64::from(*n)),
        Value::Integer(n) => Some(f64::from(*n)),
        Value::Long(n) => Some(f64::from(*n)),
        Value::LongLong(n) => Some(*n as f64),
        Value::Single(f) => Some(f64::from(*f)),
        Value::Double(f) => Some(*f),
        Value::Currency(n) => Some(*n as f64 / 10_000.0),
        Value::Text(s) => s.trim().parse::<f64>().ok(),
        _ => None,
    }
}

fn value_truthy(v: &Value) -> bool {
    match v {
        Value::Boolean(b) => *b,
        Value::Byte(n) => *n != 0,
        Value::Integer(n) => *n != 0,
        Value::Long(n) => *n != 0,
        Value::LongLong(n) => *n != 0,
        Value::Single(f) => *f != 0.0,
        Value::Double(f) => *f != 0.0,
        Value::Text(s) => s.eq_ignore_ascii_case("true"),
        _ => false,
    }
}

fn value_truthy_default_true(v: &Value) -> bool {
    match v {
        Value::Missing => true,
        other => value_truthy(other),
    }
}

fn ole_color_to_rgb(ole: u32) -> u32 {
    // OLE_COLOR is 0x00BBGGRR; convert to 0x00RRGGBB.
    let r = ole & 0xFF;
    let g = (ole >> 8) & 0xFF;
    let b = (ole >> 16) & 0xFF;
    (r << 16) | (g << 8) | b
}

fn rgb_to_ole_color(rgb: u32) -> u32 {
    let r = (rgb >> 16) & 0xFF;
    let g = (rgb >> 8) & 0xFF;
    let b = rgb & 0xFF;
    (b << 16) | (g << 8) | r
}

fn color_index_to_rgb(idx: i32) -> u32 {
    match idx {
        1 => 0x000000,
        2 => 0xFFFFFF,
        3 => 0xFF0000,
        4 => 0x00FF00,
        5 => 0x0000FF,
        6 => 0xFFFF00,
        7 => 0xFF00FF,
        8 => 0x00FFFF,
        _ => 0xFFFFFF,
    }
}

fn cmp_cell_val(a: &CellValJson, b: &CellValJson) -> Ordering {
    match (a, b) {
        (CellValJson::Empty, CellValJson::Empty) => Ordering::Equal,
        (CellValJson::Empty, _) => Ordering::Greater,
        (_, CellValJson::Empty) => Ordering::Less,
        (CellValJson::Number(x), CellValJson::Number(y)) => x.total_cmp(y),
        (CellValJson::Number(_), _) => Ordering::Less,
        (_, CellValJson::Number(_)) => Ordering::Greater,
        (CellValJson::Text(x), CellValJson::Text(y)) => {
            x.to_lowercase().cmp(&y.to_lowercase())
        }
        (CellValJson::Bool(x), CellValJson::Bool(y)) => x.cmp(y),
        _ => json_to_vba(a).text().cmp(&json_to_vba(b).text()),
    }
}

fn compute_autofill_value(seed: &[CellValJson], idx: usize, fill_type: i32) -> CellValJson {
    if seed.is_empty() {
        return CellValJson::Empty;
    }
    if fill_type == 1 {
        // xlFillCopy
        return seed[idx % seed.len()].clone();
    }
    // Check linear numeric series (2+ numeric values or explicit xlFillSeries with 1 value).
    let nums: Vec<f64> = seed
        .iter()
        .filter_map(|v| match v {
            CellValJson::Number(n) => Some(*n),
            _ => None,
        })
        .collect();
    if nums.len() == seed.len() {
        if nums.len() >= 2 {
            let step = nums[1] - nums[0];
            return CellValJson::Number(nums[0] + step * idx as f64);
        }
        if fill_type == 2 {
            return CellValJson::Number(nums[0] + idx as f64);
        }
        return CellValJson::Number(nums[0]);
    }
    // Check trailing integer pattern (`"Item 1"`, `"Item 2"` -> `"Item 3"`).
    if seed.len() == 1 {
        if let CellValJson::Text(ref s) = seed[0]
            && let Some((prefix, num)) = split_trailing_number(s) {
                return CellValJson::Text(format!("{prefix}{}", num + idx as i64));
            }
    } else if let (CellValJson::Text(s0), CellValJson::Text(s1)) = (&seed[0], &seed[1])
        && let (Some((p0, n0)), Some((p1, n1))) = (split_trailing_number(s0), split_trailing_number(s1))
            && p0 == p1 {
                let step = n1 - n0;
                return CellValJson::Text(format!("{p0}{}", n0 + step * idx as i64));
            }
    seed[idx % seed.len()].clone()
}

fn split_trailing_number(s: &str) -> Option<(&str, i64)> {
    let bytes = s.as_bytes();
    let mut i = bytes.len();
    while i > 0 && bytes[i - 1].is_ascii_digit() {
        i -= 1;
    }
    if i == bytes.len() {
        return None;
    }
    let num = s[i..].parse::<i64>().ok()?;
    Some((&s[..i], num))
}

fn matches_autofilter_criteria(val: &CellValJson, criteria: &str) -> bool {
    let crit = criteria.trim();
    for (op, rest) in [
        (">=", crit.strip_prefix(">=")),
        ("<=", crit.strip_prefix("<=")),
        ("<>", crit.strip_prefix("<>")),
        (">", crit.strip_prefix('>')),
        ("<", crit.strip_prefix('<')),
        ("=", crit.strip_prefix('=')),
    ] {
        if let Some(rhs) = rest {
            let rhs = rhs.trim();
            if let (CellValJson::Number(lhs_n), Ok(rhs_n)) = (val, rhs.parse::<f64>()) {
                return match op {
                    ">=" => *lhs_n >= rhs_n,
                    "<=" => *lhs_n <= rhs_n,
                    "<>" => *lhs_n != rhs_n,
                    ">" => *lhs_n > rhs_n,
                    "<" => *lhs_n < rhs_n,
                    "=" => *lhs_n == rhs_n,
                    _ => false,
                };
            }
            let lhs_s = json_to_vba(val).text().to_lowercase();
            let rhs_s = rhs.to_lowercase();
            return match op {
                "<>" => lhs_s != rhs_s,
                "=" => lhs_s == rhs_s,
                _ => false,
            };
        }
    }
    let lhs = json_to_vba(val).text().to_lowercase();
    lhs == crit.to_lowercase()
}

fn normalize_wsf_name(name: &str) -> String {
    let upper = name.to_ascii_uppercase();
    match upper.as_str() {
        "STDEV_S" => "STDEV.S".to_owned(),
        "STDEV_P" => "STDEV.P".to_owned(),
        "VAR_S" => "VAR.S".to_owned(),
        "VAR_P" => "VAR.P".to_owned(),
        "RANK_EQ" => "RANK.EQ".to_owned(),
        "RANK_AVG" => "RANK.AVG".to_owned(),
        "CEILING_MATH" => "CEILING.MATH".to_owned(),
        "FLOOR_MATH" => "FLOOR.MATH".to_owned(),
        "NORM_DIST" => "NORM.DIST".to_owned(),
        "NORM_S_DIST" => "NORM.S.DIST".to_owned(),
        "NORM_INV" => "NORM.INV".to_owned(),
        "NORM_S_INV" => "NORM.S.INV".to_owned(),
        "PERCENTILE_INC" => "PERCENTILE.INC".to_owned(),
        "PERCENTILE_EXC" => "PERCENTILE.EXC".to_owned(),
        "QUARTILE_INC" => "QUARTILE.INC".to_owned(),
        "QUARTILE_EXC" => "QUARTILE.EXC".to_owned(),
        _ => upper,
    }
}

fn excel_constant(name: &str) -> Option<i32> {
    Some(match name {
        "xlhierarchy" | "xlrowfield" => 1,
        "xlmeasure" | "xlcolumnfield" => 2,
        "xlset" | "xlpagefield" => 3,
        "xldatafield" => 4,
        "xlhidden" => 0,
        "xlup" => -4162,
        "xldown" => -4121,
        "xltoleft" => -4159,
        "xltoright" => -4161,
        "xlascending" => 1,
        "xldescending" => 2,
        "xlyes" => 1,
        "xlno" => 2,
        "xlguess" => 0,
        "xlvalues" => -4163,
        "xla1" => 1,
        "xlr1c1" => -4150,
        "xlformulas" => -4123,
        "xlcomments" => -4144,
        "xlcommentsthreaded" => -4184,
        "xlwhole" => 1,
        "xlpart" => 2,
        "xlbyrows" => 1,
        "xlbycolumns" => 2,
        "xlnext" => 1,
        "xlprevious" => 2,
        "xlshiftdown" => -4121,
        "xlshifttoright" => -4161,
        "xlshiftup" => -4162,
        "xlshifttoleft" => -4159,
        "xlpasteall" => -4104,
        "xlpastevalues" => -4163,
        "xlpasteformats" => -4122,
        "xlpasteformulas" => -4123,
        "xlpastevaluesandnumberformats" => 12,
        "xlpasteformulasandnumberformats" => 11,
        "xlpastespecialoperationnone" => -4142,
        "xlnone" => -4142,
        "xlcontinuous" => 1,
        "xlthin" => 2,
        "xlmedium" => -4138,
        "xlthick" => 4,
        "xlsolid" => 1,
        "xlautomatic" => -4105,
        "xlportrait" => 1,
        "xllandscape" => 2,
        "xlpaperletter" => 1,
        "xlpapera4" => 9,
        "xlsrcrange" => 1,
        "xlfilldefault" => 0,
        "xlfillcopy" => 1,
        "xlfillseries" => 2,
        "xlcalculationautomatic" => -4105,
        "xlcalculationmanual" => -4135,
        "xlsheetvisible" => -1,
        "xlsheethidden" => 0,
        "xlsheetveryhidden" => 2,
        "xlcolumnstacked" => 52,
        "xlcolumnstacked100" => 53,
        "xl3dcolumnclustered" => 54,
        "xl3dcolumnstacked" => 55,
        "xl3dcolumnstacked100" => 56,
        "xl3dcolumn" => -4100,
        "xlbarstacked" => 58,
        "xlbarstacked100" => 59,
        "xl3dbarclustered" => 60,
        "xl3dbarstacked" => 61,
        "xl3dbarstacked100" => 62,
        "xllinestacked" => 63,
        "xllinestacked100" => 64,
        "xl3dline" => -4101,
        "xlareastacked" => 76,
        "xlareastacked100" => 77,
        "xl3darea" => -4098,
        "xl3dareastacked" => 78,
        "xl3dareastacked100" => 79,
        "xl3dpie" => -4102,
        "xldoughnut" => -4120,
        "xlxyscattersmooth" => 72,
        "xlxyscatterlines" => 74,
        "xllinemarkers" => 65,
        "xllinemarkersstacked" => 66,
        "xllinemarkersstacked100" => 67,
        "xlpieexploded" => 69,
        "xl3dpieexploded" => 70,
        "xlxyscattersmoothnomarkers" => 73,
        "xlxyscatterlinesnomarkers" => 75,
        "xldoughnutexploded" => 80,
        "xlradarmarkers" => 81,
        "xlbubble3deffect" => 87,
        "xlcylindercolclustered" => 92,
        "xlcylindercolstacked" => 93,
        "xlcylindercolstacked100" => 94,
        "xlcylinderbarclustered" => 95,
        "xlcylinderbarstacked" => 96,
        "xlcylinderbarstacked100" => 97,
        "xlcylindercol" => 98,
        "xlconecolclustered" => 99,
        "xlconecolstacked" => 100,
        "xlconecolstacked100" => 101,
        "xlconebarclustered" => 102,
        "xlconebarstacked" => 103,
        "xlconebarstacked100" => 104,
        "xlconecol" => 105,
        "xlpyramidcolclustered" => 106,
        "xlpyramidcolstacked" => 107,
        "xlpyramidcolstacked100" => 108,
        "xlpyramidbarclustered" => 109,
        "xlpyramidbarstacked" => 110,
        "xlpyramidbarstacked100" => 111,
        "xlpyramidcol" => 112,
        "xlbubble" => 15,
        "xlradar" => -4151,
        "xlradarfilled" => 82,
        "xlpieofpie" => 68,
        "xlbarofpie" => 71,
        "xlstockhlc" => 88,
        "xlstockohlc" => 89,
        "xlstockvhlc" => 90,
        "xlstockvohlc" => 91,
        "xlsurface" => 83,
        "xlsurfacewireframe" => 84,
        "xlsurfacetopview" => 85,
        "xlsurfacetopviewwireframe" => 86,
        "xlcombocolumnclusteredline" => 113,
        "xlcombocolumnclusteredlinesecondaryaxis" => 114,
        "xlcomboareastackedcolumnclustered" => 115,
        "xlwaterfall" => 119,
        "xlhistogram" => 118,
        "xlpareto" => 122,
        "xlfunnel" => 123,
        "xlboxwhisker" => 121,
        "xlcombo" => -4152,
        "xlsuggestedchart" => -2,
        "xlothercombinations" => 116,
        "xlcolumnclusteredex" => 124,
        "xlcolumnstackedex" => 125,
        "xlcolumnstacked100ex" => 126,
        "xllineex" => 127,
        "xllinestackedex" => 128,
        "xllinestacked100ex" => 129,
        "xlpieex" => 130,
        "xldoughnutex" => 131,
        "xlbarclusteredex" => 132,
        "xlbarstackedex" => 133,
        "xlbarstacked100ex" => 134,
        "xlareaex" => 135,
        "xlareastackedex" => 136,
        "xlareastacked100ex" => 137,
        "xlxyscatterex" => 138,
        "xlbubbleex" => 139,
        "xlregionmap" => 140,
        "xltreemap" => 117,
        "xlsunburst" => 120,
        "adopenstatic" => 3,
        "adopenforwardonly" | "adstateclosed" => 0,
        "adcmdstoredproc" | "adparamreturnvalue" => 4,
        "adparaminput" => 1,
        "adparamoutput" => 2,
        "adparaminputoutput" | "adinteger" => 3,
        "adsmallint" => 2,
        "adsingle" => 4,
        "adboolean" => 11,
        "adtinyint" => 16,
        "adunsignedtinyint" => 17,
        "adunsignedsmallint" => 18,
        "adunsignedint" => 19,
        "adunsignedbigint" => 21,
        "adbigint" => 20,
        "adguid" => 72,
        "adcurrency" => 6,
        "addecimal" => 14,
        "addate" => 7,
        "adchar" => 129,
        "adwchar" => 130,
        "adlongvarchar" => 201,
        "adlongvarwchar" => 203,
        "adbinary" => 128,
        "adnumeric" => 131,
        "addbdate" => 133,
        "addbtime" => 134,
        "addbtimestamp" => 135,
        "advarchar" => 200,
        "advarbinary" => 204,
        "adlongvarbinary" => 205,
        "addouble" => 5,
        "advarwchar" => 202,
        "adlockreadonly" | "adstateopen" | "adcmdtext" => 1,
        "xland" => 1,
        "xlor" => 2,
        "xlfiltervalues" => 7,
        "adexecutenorecords" => 128,
        "adcmdunspecified" | "adgetrowsrest" => -1,
        "xlcolumnclustered" => 51,
        "xlline" => 4,
        "xlpie" => 5,
        "xlbarclustered" => 57,
        "xlarea" => 1,
        "xlxyscatter" => -4169,
        "xlcelltypevisible" => 12,
        "xlcelltypelastcell" => 11,
        "xlcelltypecomments" => -4144,
        "xlnumbers" => 1,
        "xltextvalues" => 2,
        "xllogical" => 4,
        "xlerrors" => 16,
        "xlcelltypeconstants" => 2,
        "xlcelltypeformulas" => -4123,
        "xlcelltypeblanks" => 4,
        "msoshaperectangle" => 1,
        "msoshapeoval" => 9,
        _ => return None,
    })
}

#[cfg(test)]
mod tests {
    use super::whole_rows;

    #[test]
    fn only_whole_rows_and_columns_are_inserted_and_deleted() {
        assert_eq!(whole_rows("Insert", (1, 0, 2, 16_383)).ok(), Some(true));
        assert_eq!(whole_rows("Delete", (0, 1, 1_048_575, 1)).ok(), Some(false));
        for part in [(1, 0, 1, 2), (1, 1, 1, 16_383), (0, 0, 9, 0)] {
            assert_eq!(whole_rows("Delete", part).unwrap_err().number, 1004, "{part:?}");
        }
    }
}

#[cfg(test)]
#[test]
fn chart_selectors_are_not_template_numbers() {
    for (name, id) in [("xlcombo",-4152),("xlsuggestedchart",-2),("xlothercombinations",116),("xlcolumnclusteredex",124),("xlbubbleex",139),("xlregionmap",140)] {
        assert_eq!(excel_constant(name),Some(id));
    }
}

#[cfg(test)]
mod cube_tests {
    use super::*;

    fn inspect(snapshot: WorkbookSnapshot) {
        let mut host = ExcelHost::new(snapshot, SandboxConfig::default(), IbisVbaHostVtable::none());
        let module = ibis_vba::parse_module(r#"Function ReadCube()
    Dim pt As Object, field As Object, n As Long
    Set pt = ActiveSheet.PivotTables(1)
    If Not pt.PivotCache.OLAP Then Exit Function
    For Each field In pt.CubeFields
        If field.CubeFieldType = xlMeasure Then n = n + 1
    Next field
    ReadCube = pt.CubeFields.Count & ":" & n & ":" & pt.CubeFields.Item(5).Caption & ":" & pt.CubeFields("[IbisRows].[Region]").Orientation & ":" & ActiveSheet.Range("F4").Value
End Function
Function FindEast()
    Dim pt As Object, m As String
    Set pt = ActiveSheet.PivotTables(1)
    m = pt.CubeFields(5).Name
    FindEast = pt.GetPivotData(m).Value & ":" & pt.GetPivotData(m, "Region", "East").Value & ":" & pt.GetPivotData(m, "[IbisRows].[Region]", "[IbisRows].[Region].&[West]").Value
End Function
Function BadIndex()
    BadIndex = ActiveSheet.PivotTables(1).CubeFields(0).Name
End Function
Function Split()
    Range("E2").Delete xlShiftUp
End Function"#).unwrap();
        let mut session = module.load().unwrap();
        let result = session.invoke_with_host("ReadCube", &[], &mut host).unwrap();
        assert_eq!(result.value.text(), "5:3:Total:1:16");
        assert_eq!(session.invoke_with_host("FindEast", &[], &mut host).unwrap().value.text(), "16:7:9");
        for method in ["BadIndex", "Split"] {
            let error = session.invoke_with_host(method, &[], &mut host).unwrap_err();
            assert_eq!(error.number, 1004);
        }
        assert!(host.mutations.is_empty());
    }

    #[test]
    #[ignore = "needs the snapshot produced by excel_cube_snapshot_roundtrip"]
    fn excel_cube_vba() {
        let root = std::path::PathBuf::from(std::env::var_os("IBIS_CUBE_252").expect("fixture directory"));
        let data = std::fs::read(root.join("cube-host.json")).unwrap();
        let mut snapshot: WorkbookSnapshot = serde_json::from_slice(&data).unwrap();
        snapshot.read_only = false;
        snapshot.applied_by_editor = true;
        inspect(snapshot);
    }
}

#[test]
fn curdir_exposes_only_the_workbook_folder() {
    let mut host = ExcelHost::new(WorkbookSnapshot::default(), SandboxConfig::default(), IbisVbaHostVtable::none());
    assert_eq!(host.current_directory(None).unwrap_err().number, 70);
    let folder = std::env::temp_dir().canonicalize().unwrap();
    host.sandbox_config.workbook_path = Some(folder.join("probe.xlsm").to_string_lossy().into_owned());
    let actual = host.current_directory(None).unwrap();
    assert_eq!(std::path::Path::new(&actual).canonicalize().unwrap(), folder);
    assert_eq!(host.current_directory(Some("..")).unwrap_err().number, 68);
    #[cfg(windows)]
    if actual.as_bytes().get(1) == Some(&b':') {
        assert_eq!(host.current_directory(Some(&actual[..1])).unwrap(), actual);
    }
}

#[test]
fn binary_and_random_updates_preserve_untouched_bytes() {
    let dir = std::env::temp_dir().join(format!("ibis-update-{}", std::process::id()));
    std::fs::create_dir(&dir).unwrap();
    let file = dir.join("records.dat");
    let mut host = ExcelHost::new(WorkbookSnapshot::default(), SandboxConfig {
        workbook_path: Some(dir.join("book.xlsm").to_string_lossy().into_owned()),
        ..Default::default()
    }, IbisVbaHostVtable::none());
    let mut module = ibis_vba::parse_module(r#"Function UpdateRecords()
    Dim n As Integer
    Open "records.dat" For Binary Access Read Write As #1
    UpdateRecords = LOF(1) & ":" & Seek(1)
    Get #1, 1, n
    UpdateRecords = UpdateRecords & ":" & n
    n = 42
    Put #1, 3, n
    Close #1
    Open "records.dat" For Random Access Write As #2 Len = 2
    n = 63
    Put #2, 3, n
    UpdateRecords = UpdateRecords & ":" & LOF(2)
    Close #2
End Function"#).unwrap().load().unwrap();
    std::fs::write(&file, [7,0,8,0,9,0,10,0]).unwrap();
    let result = module.invoke_with_host("UpdateRecords", &[], &mut host).unwrap();
    assert_eq!(result.value.text(), "8:1:7:8");
    assert_eq!(std::fs::read(&file).unwrap(), [7,0,42,0,63,0,10,0]);
    host.sandbox_config.read_only = true;
    assert!(module.invoke_with_host("UpdateRecords", &[], &mut host).is_err());
    assert_eq!(std::fs::read(&file).unwrap(), [7,0,42,0,63,0,10,0]);
    let mut implicit = ibis_vba::parse_module(r#"Function ChangeFirst()
    Dim n As Integer
    Open "records.dat" For Binary As #1
    Get #1, 1, n
    ChangeFirst = n
    Close #1
    Open "records.dat" As #2 Len = 2
    n = 11
    Put #2, 1, n
    Close #2
End Function"#).unwrap().load().unwrap();
    host.sandbox_config.read_only = false;
    assert_eq!(implicit.invoke_with_host("ChangeFirst", &[], &mut host).unwrap().value.text(), "7");
    assert_eq!(std::fs::read(&file).unwrap(), [11,0,42,0,63,0,10,0]);
    std::fs::remove_file(file).unwrap();
    std::fs::remove_dir(dir).unwrap();
}

#[test]
fn binary_lock_modes_and_handle_release() {
    let dir = std::env::temp_dir().join(format!("ibis-lock-{}", std::process::id()));
    std::fs::create_dir(&dir).unwrap();
    let file = dir.join("records.dat");
    std::fs::write(&file, [7, 0]).unwrap();
    let mut host = ExcelHost::new(WorkbookSnapshot::default(), SandboxConfig {
        workbook_path: Some(dir.join("book.xlsm").to_string_lossy().into_owned()),
        ..Default::default()
    }, IbisVbaHostVtable::none());
    for (clause, expected) in [
        ("Lock Read", "70:0"), ("Lock Write", "0:70"),
        ("Lock Read Write", "70:70"), ("Shared", "0:0"),
    ] {
        let source = format!(r#"Function CheckLock()
    Open "records.dat" For Binary Access Read {clause} As #1
    On Error Resume Next
    Open "records.dat" For Binary Access Read Shared As #2
    CheckLock = Err.Number
    Close #2
    Err.Clear
    Open "records.dat" For Binary Access Write Shared As #3
    CheckLock = CheckLock & ":" & Err.Number
    Close
End Function"#);
        let mut session = ibis_vba::parse_module(&source).unwrap().load().unwrap();
        assert_eq!(session.invoke_with_host("CheckLock", &[], &mut host).unwrap().value.text(), expected);
    }
    #[cfg(windows)]
    {
        let reader = host.open_shared_input("records.dat", ibis_vba::FileLock { read: false, write: true }).unwrap();
        assert!(std::fs::File::open(&file).is_ok());
        assert!(std::fs::OpenOptions::new().write(true).open(&file).is_err());
        drop(reader);
        assert!(std::fs::OpenOptions::new().write(true).open(&file).is_ok());
    }
    assert_eq!(std::fs::read(&file).unwrap(), [7, 0]);
    std::fs::remove_file(file).unwrap();
    std::fs::remove_dir(dir).unwrap();
}
