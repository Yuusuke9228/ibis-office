// SPDX-License-Identifier: AGPL-3.0-only

use std::collections::BTreeMap;

use ibis_doc_model::{CellRange, Rgb, SlideId, sheet_command::SortBy};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, MAX_RANGE_OBJECTS, RangeView, WorksheetHost, XL_CREATOR_CODE, address_flag,
    excel_index, international, range_geometry_argument,
};
use super::{
    format_conditions,
    range_format::{color_long, from_color_long},
};

const BASE: u64 = 1 << 39;
const FIELDS_BASE: u64 = BASE + MAX_RANGE_OBJECTS as u64;
const FIELD_BASE: u64 = FIELDS_BASE + MAX_RANGE_OBJECTS as u64;
const COLOR_BASE: u64 = FIELD_BASE + MAX_RANGE_OBJECTS as u64;
const MAX_SORT_LEVELS: usize = 64;

pub(super) const ADD_PARAMETERS: &[&str] = &[
    "key",
    "sorton",
    "order",
    "customorder",
    "dataoption",
    "subfield",
];

#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(super) enum Owner {
    Worksheet(SlideId),
    Table(u64),
}

#[derive(Clone, Copy)]
pub(super) enum Object {
    Sort(usize),
    Fields(usize),
    Field(usize),
    Color(usize),
}

impl Object {
    fn value(self) -> Value {
        let handle = match self {
            Self::Sort(index) => BASE + index as u64,
            Self::Fields(index) => FIELDS_BASE + index as u64,
            Self::Field(index) => FIELD_BASE + index as u64,
            Self::Color(index) => COLOR_BASE + index as u64,
        };
        Value::Object(ObjectHandle(handle))
    }

    pub(super) fn class(self) -> &'static str {
        match self {
            Self::Sort(_) => "Sort",
            Self::Fields(_) => "SortFields",
            Self::Field(_) => "SortField",
            Self::Color(_) => "SortOnValue",
        }
    }
}

struct SortPlan {
    owner: Owner,
    range: Option<ObjectHandle>,
    fields: Vec<usize>,
    header: bool,
    by_column: bool,
    match_case: bool,
}

struct Field {
    plan: usize,
    key: ObjectHandle,
    ascending: bool,
    criterion: Criterion,
}

enum Criterion {
    Values {
        text_as_number: bool,
        custom_order: Option<String>,
    },
    CellColor(Option<Rgb>),
    FontColor(Option<Rgb>),
    Icon(Option<(String, u32)>),
}

impl Criterion {
    fn code(&self) -> i32 {
        match self {
            Self::Values { .. } => 0,
            Self::CellColor(_) => 1,
            Self::FontColor(_) => 2,
            Self::Icon(_) => 3,
        }
    }

    fn color(&self) -> Result<Option<Rgb>, HostError> {
        match self {
            Self::CellColor(color) | Self::FontColor(color) => Ok(*color),
            _ => Err(HostError::new(
                438,
                "This sort field does not sort by color",
            )),
        }
    }
}

#[derive(Default)]
pub(super) struct Objects {
    owners: BTreeMap<Owner, usize>,
    plans: Vec<SortPlan>,
    fields: Vec<Option<Field>>,
}

impl Objects {
    pub(super) fn find(&self, handle: ObjectHandle) -> Option<Object> {
        let id = usize::try_from(handle.0.checked_sub(BASE)?).ok()?;
        match id / MAX_RANGE_OBJECTS {
            0 if id < self.plans.len() => Some(Object::Sort(id)),
            1 if id % MAX_RANGE_OBJECTS < self.plans.len() => {
                Some(Object::Fields(id % MAX_RANGE_OBJECTS))
            }
            2 if id % MAX_RANGE_OBJECTS < self.fields.len() => {
                Some(Object::Field(id % MAX_RANGE_OBJECTS))
            }
            3 if id % MAX_RANGE_OBJECTS < self.fields.len() => {
                Some(Object::Color(id % MAX_RANGE_OBJECTS))
            }
            _ => None,
        }
    }

    fn field(&self, index: usize) -> Result<&Field, HostError> {
        self.fields[index].as_ref().ok_or_else(unavailable)
    }
}

fn unavailable() -> HostError {
    HostError::new(91, "The sort field or its owner is no longer available")
}

fn option(value: Option<&Value>, default: i64, allowed: &[i64]) -> Result<i64, HostError> {
    let selected = range_geometry_argument(value)?.unwrap_or(default);
    if !allowed.contains(&selected) {
        return Err(HostError::new(1004, "Unsupported sort option"));
    }
    Ok(selected)
}

impl WorksheetHost<'_> {
    pub(super) fn sort_object(&mut self, owner: Owner) -> Result<Option<Value>, HostError> {
        let objects = &mut self.ranges.sorts;
        if let Some(&id) = objects.owners.get(&owner) {
            return Ok(Some(Object::Sort(id).value()));
        }
        if objects.plans.len() == MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "VBA sort object limit exceeded"));
        }
        let id = objects.plans.len();
        objects.plans.push(SortPlan {
            owner,
            range: None,
            fields: Vec::new(),
            header: matches!(owner, Owner::Table(_)),
            by_column: false,
            match_case: false,
        });
        objects.owners.insert(owner, id);
        Ok(Some(Object::Sort(id).value()))
    }

    fn sort_worksheet(&self, owner: Owner) -> Result<SlideId, HostError> {
        match owner {
            Owner::Worksheet(sheet) => self.sheet(sheet).map(|_| sheet),
            Owner::Table(table) => self
                .table_from_handle(ObjectHandle(table))
                .map(|(sheet, _, _)| sheet)
                .map_err(|_| unavailable()),
        }
    }

    fn sort_area(&self, plan: &SortPlan) -> Result<(SlideId, CellRange), HostError> {
        match plan.owner {
            Owner::Worksheet(sheet) => {
                let range = plan
                    .range
                    .ok_or_else(|| HostError::new(1004, "Sort needs SetRange"))?;
                Ok((sheet, self.range(range)?.areas[0]))
            }
            Owner::Table(object) => {
                let (sheet, _, table) = self
                    .table_from_handle(ObjectHandle(object))
                    .map_err(|_| unavailable())?;
                Ok((
                    sheet,
                    CellRange {
                        last_row: table.range.last_row.saturating_sub(table.totals_rows),
                        ..table.range
                    },
                ))
            }
        }
    }

    fn checked_sort_range(&self, sheet: SlideId, value: &Value) -> Result<ObjectHandle, HostError> {
        let Value::Object(handle) = *value else {
            return Err(HostError::new(13, "Sort expects a Range"));
        };
        let range = self.range(handle)?;
        if range.worksheet != sheet || range.view == RangeView::Areas || range.areas.len() != 1 {
            return Err(HostError::new(
                1004,
                "Sort expects a contiguous range on its worksheet",
            ));
        }
        Ok(handle)
    }

    fn apply_sort_plan(&mut self, index: usize) -> Result<Value, HostError> {
        let plan = &self.ranges.sorts.plans[index];
        let (sheet, area) = self.sort_area(plan)?;
        if plan.fields.is_empty() {
            return Err(HostError::new(1004, "Sort has no key fields"));
        }
        let mut keys = Vec::with_capacity(plan.fields.len());
        for &id in &plan.fields {
            let field = self.ranges.sorts.field(id)?;
            let axis =
                self.sort_key_axis(sheet, area, &Value::Object(field.key), plan.by_column)?;
            let top = field.ascending;
            let by = match &field.criterion {
                Criterion::Values {
                    custom_order: Some(order),
                    ..
                } => {
                    let separator = international::separator(self, 5, ',');
                    let list = order
                        .split(separator)
                        .map(|entry| entry.trim().to_owned())
                        .collect();
                    SortBy::CustomList {
                        list,
                        ascending: top,
                    }
                }
                Criterion::Values {
                    text_as_number: true,
                    ..
                } => SortBy::ValueTextAsNumbers(top),
                Criterion::Values { .. } => SortBy::Value(top),
                Criterion::CellColor(color) => SortBy::CellColor { color: *color, top },
                Criterion::FontColor(color) => SortBy::FontColor { color: *color, top },
                Criterion::Icon(Some((set, icon))) if !plan.by_column => SortBy::Icon {
                    icon_set: set.clone(),
                    icon_id: *icon,
                    top,
                },
                Criterion::Icon(_) => {
                    return Err(HostError::new(
                        1004,
                        "Icon sorting requires a row sort and SetIcon",
                    ));
                }
            };
            keys.push((axis, by));
        }
        let header = plan.header && !plan.by_column;
        self.apply_sort_keys(sheet, area, keys, header, plan.by_column, plan.match_case)?;
        Ok(Value::Empty)
    }

    pub(super) fn sort_member(
        &mut self,
        object: Object,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        match object {
            Object::Sort(index) => self.sort_plan_member(index, name, arguments),
            Object::Fields(index) => self.sort_fields_member(index, name, arguments),
            Object::Field(index) => self.sort_field_member(index, name, arguments),
            Object::Color(index) => {
                let field = self.ranges.sorts.field(index)?;
                self.sort_worksheet(self.ranges.sorts.plans[field.plan].owner)?;
                if matches!((name, arguments), ("color", [])) {
                    return Ok(Some(color_long(field.criterion.color()?.unwrap_or(Rgb(0)))));
                }
                Ok(None)
            }
        }
    }

    fn sort_plan_member(
        &mut self,
        index: usize,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let plan = &self.ranges.sorts.plans[index];
        let sheet = self.sort_worksheet(plan.owner)?;
        Ok(Some(match (name, args) {
            ("parent", []) => Value::Object(match plan.owner {
                Owner::Worksheet(_) => self.worksheet_object(sheet),
                Owner::Table(table) => ObjectHandle(table),
            }),
            ("application", []) => Value::Object(APPLICATION_OBJECT),
            ("creator", []) => Value::Long(XL_CREATOR_CODE),
            ("sortfields", []) => Object::Fields(index).value(),
            ("sortfields", args) => return self.sort_fields_member(index, "item", args),
            ("header", []) => Value::Long(if plan.header { 1 } else { 2 }),
            ("orientation", []) => Value::Long(if plan.by_column { 2 } else { 1 }),
            ("matchcase", []) => Value::Boolean(plan.match_case),
            ("sortmethod", []) => Value::Long(1),
            ("rng", []) => {
                let (sheet, area) = self.sort_area(plan)?;
                return self.register_range(sheet, [area].into(), RangeView::Cells);
            }
            ("setrange", [range]) => {
                if matches!(plan.owner, Owner::Table(_)) {
                    return Err(HostError::new(1004, "A table sort uses its table range"));
                }
                let range = self.checked_sort_range(sheet, range)?;
                self.ranges.sorts.plans[index].range = Some(range);
                Value::Empty
            }
            ("apply", []) => self.apply_sort_plan(index)?,
            ("setrange", []) => return Err(HostError::new(449, "SetRange requires Range")),
            ("setrange" | "apply", _) => {
                return Err(HostError::new(450, "Wrong number of Sort arguments"));
            }
            _ => return Ok(None),
        }))
    }

    fn sort_fields_member(
        &mut self,
        index: usize,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let sheet = self.sort_worksheet(self.ranges.sorts.plans[index].owner)?;
        let objects = &mut self.ranges.sorts;
        let plan = &mut objects.plans[index];
        Ok(Some(match (name, args) {
            ("application", []) => Value::Object(APPLICATION_OBJECT),
            ("creator", []) => Value::Long(XL_CREATOR_CODE),
            ("parent", []) => Object::Sort(index).value(),
            ("count", []) => Value::Long(plan.fields.len() as i32),
            ("item", [] | [Value::Missing]) => {
                return Err(HostError::new(449, "Item requires Index"));
            }
            ("item", [index]) => {
                let entry = excel_index(index, MAX_SORT_LEVELS as u32 - 1)? as usize;
                Object::Field(
                    *plan
                        .fields
                        .get(entry)
                        .ok_or_else(|| HostError::new(9, "Sort field index is out of range"))?,
                )
                .value()
            }
            ("clear", []) => {
                for id in plan.fields.drain(..) {
                    objects.fields[id] = None;
                }
                Value::Empty
            }
            ("add" | "add2", args) => self.add_sort_field(index, sheet, name, args)?,
            ("item" | "clear", _) => {
                return Err(HostError::new(450, "Wrong number of SortFields arguments"));
            }
            _ => return Ok(None),
        }))
    }

    fn add_sort_field(
        &mut self,
        index: usize,
        sheet: SlideId,
        name: &str,
        args: &[Value],
    ) -> Result<Value, HostError> {
        if args.len() > if name == "add" { 5 } else { 6 } {
            return Err(HostError::new(450, "Too many SortFields arguments"));
        }
        let Some(key) = args.first().filter(|&value| *value != Value::Missing) else {
            return Err(HostError::new(449, "SortFields.Add requires Key"));
        };
        let key = self.checked_sort_range(sheet, key)?;
        let sort_on = option(args.get(1), 0, &[0, 1, 2, 3])?;
        let ascending = option(args.get(2), 1, &[1, 2])? == 1;
        let custom_order = match args.get(3) {
            None | Some(Value::Missing) => None,
            Some(Value::Text(text)) if text.is_empty() => None,
            Some(Value::Text(text)) if text.len() <= 4096 => Some(text.clone()),
            _ => return Err(HostError::new(1004, "Sort requires a custom order string")),
        };
        let text_as_number = option(args.get(4), 0, &[0, 1])? == 1;
        if sort_on != 0 && (text_as_number || custom_order.is_some()) {
            return Err(HostError::new(
                1004,
                "CustomOrder and DataOption require a value sort",
            ));
        }
        let criterion = match sort_on {
            1 => Criterion::CellColor(None),
            2 => Criterion::FontColor(None),
            3 => Criterion::Icon(None),
            _ => Criterion::Values {
                text_as_number,
                custom_order,
            },
        };
        if args.get(5).is_some_and(|value| *value != Value::Missing) {
            return Err(HostError::new(
                1004,
                "Sort SubField requires a linked data type",
            ));
        }
        let objects = &mut self.ranges.sorts;
        let plan = &mut objects.plans[index];
        if plan.fields.len() == MAX_SORT_LEVELS || objects.fields.len() == MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "VBA sort field limit exceeded"));
        }
        let field = objects.fields.len();
        objects.fields.push(Some(Field {
            plan: index,
            key,
            ascending,
            criterion,
        }));
        plan.fields.push(field);
        Ok(Object::Field(field).value())
    }

    fn sort_field_member(
        &mut self,
        index: usize,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let field = self.ranges.sorts.field(index)?;
        let plan_index = field.plan;
        let plan = &self.ranges.sorts.plans[plan_index];
        self.sort_worksheet(plan.owner)?;
        Ok(Some(match (name, args) {
            ("key", []) => Value::Object(field.key),
            ("order", []) => Value::Long(if field.ascending { 1 } else { 2 }),
            ("sorton", []) => Value::Long(field.criterion.code()),
            ("dataoption", []) => Value::Long(i32::from(matches!(
                field.criterion,
                Criterion::Values {
                    text_as_number: true,
                    ..
                }
            ))),
            ("customorder", []) => Value::Text(match &field.criterion {
                Criterion::Values { custom_order, .. } => custom_order.clone().unwrap_or_default(),
                _ => String::new(),
            }),
            ("sortonvalue", []) => {
                field.criterion.color()?;
                Object::Color(index).value()
            }
            ("seticon", [value]) if matches!(field.criterion, Criterion::Icon(_)) => {
                let icon = format_conditions::sort_icon(value)
                    .ok_or_else(|| HostError::new(13, "SetIcon requires an Excel Icon"))?;
                self.ranges.sorts.fields[index]
                    .as_mut()
                    .ok_or_else(unavailable)?
                    .criterion = Criterion::Icon(Some(icon));
                Value::Empty
            }
            ("seticon", _) => {
                return Err(HostError::new(
                    1004,
                    "SetIcon requires an icon sort field and an Icon",
                ));
            }
            ("priority", []) => Value::Long(
                plan.fields
                    .iter()
                    .position(|&id| id == index)
                    .ok_or_else(unavailable)? as i32
                    + 1,
            ),
            ("parent", []) => Object::Fields(plan_index).value(),
            ("application", []) => Value::Object(APPLICATION_OBJECT),
            ("creator", []) => Value::Long(XL_CREATOR_CODE),
            ("delete", []) => {
                self.ranges.sorts.plans[plan_index]
                    .fields
                    .retain(|&id| id != index);
                self.ranges.sorts.fields[index] = None;
                Value::Empty
            }
            _ => return Ok(None),
        }))
    }

    pub(super) fn set_sort_member(
        &mut self,
        object: Object,
        name: &str,
        args: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        let readonly = || HostError::new(438, "Sort property is unavailable for assignment");
        if !args.is_empty() {
            return Err(readonly());
        }
        match object {
            Object::Sort(index) => {
                let owner = self.ranges.sorts.plans[index].owner;
                self.sort_worksheet(owner)?;
                let plan = &mut self.ranges.sorts.plans[index];
                match name {
                    "header" => plan.header = option(Some(&value), 2, &[1, 2])? == 1,
                    "orientation" => {
                        let orientation = option(Some(&value), 1, &[1, 2])?;
                        if orientation == 2 && matches!(owner, Owner::Table(_)) {
                            return Err(HostError::new(1004, "Table sorts must reorder rows"));
                        }
                        plan.by_column = orientation == 2;
                    }
                    "matchcase" => plan.match_case = address_flag(Some(&value), false)?,
                    // PinYin is the default ordering. Alternative collation is unsupported.
                    "sortmethod" => {
                        option(Some(&value), 1, &[1])?;
                    }
                    _ => return Err(readonly()),
                }
            }
            Object::Field(index) => {
                let field = self.ranges.sorts.field(index)?;
                let plan_index = field.plan;
                self.sort_worksheet(self.ranges.sorts.plans[plan_index].owner)?;
                if name == "priority" {
                    let fields = &mut self.ranges.sorts.plans[plan_index].fields;
                    let target = range_geometry_argument(Some(&value))?
                        .filter(|priority| (1..=fields.len() as i64).contains(priority))
                        .ok_or_else(|| HostError::new(1004, "Invalid sort field priority"))?
                        as usize
                        - 1;
                    let old = fields
                        .iter()
                        .position(|&id| id == index)
                        .ok_or_else(unavailable)?;
                    fields.remove(old);
                    fields.insert(target, index);
                    return Ok(());
                }
                let field = self.ranges.sorts.fields[index]
                    .as_mut()
                    .ok_or_else(unavailable)?;
                match name {
                    "order" => field.ascending = option(Some(&value), 1, &[1, 2])? == 1,
                    "dataoption"
                        if let Criterion::Values { text_as_number, .. } = &mut field.criterion =>
                    {
                        *text_as_number = option(Some(&value), 0, &[0, 1])? == 1;
                    }
                    _ => return Err(readonly()),
                }
            }
            Object::Color(index) => {
                let field = self.ranges.sorts.field(index)?;
                self.sort_worksheet(self.ranges.sorts.plans[field.plan].owner)?;
                let field = self.ranges.sorts.fields[index]
                    .as_mut()
                    .ok_or_else(unavailable)?;
                match (name, &mut field.criterion) {
                    ("color", Criterion::CellColor(color) | Criterion::FontColor(color)) => {
                        *color = Some(from_color_long(&value)?);
                    }
                    _ => return Err(readonly()),
                }
            }
            Object::Fields(_) => return Err(readonly()),
        }
        Ok(())
    }

    pub(super) fn sort_field_items(&self, index: usize) -> Result<Option<Vec<Value>>, HostError> {
        let plan = &self.ranges.sorts.plans[index];
        self.sort_worksheet(plan.owner)?;
        Ok(Some(
            plan.fields
                .iter()
                .map(|&id| Object::Field(id).value())
                .collect(),
        ))
    }
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank};

    use crate::vba_host::run_workbook_macro;

    #[test]
    fn vba_worksheet_sort_runs_the_recorded_sortfields_workflow() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub SortRows()
    Dim rules As SortFields, field As SortField, oldField As SortField
    Range("B1:C5").Value2 = Array("Group", "Amount")
    Range("B2:B5").Value2 = Application.Transpose(Array("b", "a", "b", "a"))
    Range("C2:C5").Value2 = Application.Transpose(Array(9, 2, 4, 30))
    Range("D2").Value2 = 999
    With ThisWorkbook.Worksheets("Sheet1").Sort
        .SortFields.Clear
        Set rules = .SortFields
        Set field = rules.Add2(Key:=Range("B2:B5"), SortOn:=xlSortOnValues, Order:=xlAscending)
        Set oldField = rules.Add(Key:=Range("C2:C5"), DataOption:=xlSortNormal)
        oldField.Order = xlDescending
        .SetRange Rng:=Range("B1:C5")
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        Debug.Print .Rng.Address, rules.Count, rules(2).Priority
        For Each field In rules
            Debug.Print field.Key.Address, field.Order
        Next
        .Apply
        Debug.Print Range("B1").Value2, Range("B2").Value2, Range("C2").Value2, Range("C3").Value2
        Debug.Print Range("B4").Value2, Range("C4").Value2, Range("C5").Value2, Range("D2").Value2
        rules.Clear
        On Error Resume Next
        Debug.Print oldField.Order
        Debug.Print Err.Number, rules.Count
        Err.Clear
        .Apply
        Debug.Print Err.Number, Range("C2").Value2
    End With
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "SortRows", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "$B$1:$C$5\t2\t2",
                "$B$2:$B$5\t1",
                "$C$2:$C$5\t2",
                "Group\ta\t30\t2",
                "b\t9\t4\t999",
                "91\t0",
                "1004\t30",
            ]
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
    }

    #[test]
    fn vba_table_sort_tracks_the_table_source_and_excludes_its_totals_row() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub SortTable()
    Dim table As ListObject, first As SortField
    Range("A1:A4").Value2 = Application.Transpose(Array("Rank", "low", "high", "medium"))
    Set table = ActiveSheet.ListObjects.Add(xlSrcRange, Range("A1:A4"), , xlYes)
    table.ShowTotals = True
    table.TotalsRowRange.Value2 = "Totals"
    With table.Sort
        Set first = .SortFields.Add(Key:=table.DataBodyRange, CustomOrder:="high,medium,low")
        Debug.Print .Parent Is table, .Rng.Address, .Header
        .Apply
        Debug.Print Range("A1").Value2, Range("A2").Value2, Range("A3").Value2, Range("A4").Value2, Range("A5").Value2
        On Error Resume Next
        .SetRange Range("A1:A2")
        Debug.Print Err.Number, .Rng.Address
        Err.Clear
        .Orientation = xlLeftToRight
        Debug.Print Err.Number, .Orientation
        first.Delete
        Debug.Print .SortFields.Count
    End With
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "SortTable", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "True\t$A$1:$A$4\t1",
                "Rank\thigh\tmedium\tlow\tTotals",
                "1004\t$A$1:$A$4",
                "1004\t1",
                "0",
            ]
        );
    }

    #[test]
    fn vba_sortfields_apply_color_and_icon_keys_and_keep_live_priorities() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub SortByAppearance()
    Dim priority As SortField, fill As SortField, icon As SortField
    Dim lights As IconSetCondition
    Range("A1:A5").Value2 = Application.Transpose(Array("Number", 9, 8, 1, 3))
    Range("A3").Interior.Color = RGB(255, 0, 0)
    Range("A5").Interior.Color = RGB(255, 0, 0)
    With ActiveSheet.Sort
        Set priority = .SortFields.Add(Range("A2:A5"))
        Set fill = .SortFields.Add(Range("A2:A5"), xlSortOnCellColor)
        fill.SortOnValue.Color = RGB(255, 0, 0)
        fill.Priority = 1
        Debug.Print .SortFields(1) Is fill, priority.Priority, fill.SortOnValue.Color
        .SetRange Range("A1:A5")
        .Header = xlYes
        .Apply
        Debug.Print Range("A2").Value2, Range("A3").Value2, Range("A4").Value2, Range("A5").Value2
        .SortFields.Clear
        Range("C1:C4").Value2 = Application.Transpose(Array("Score", 10, 90, 50))
        Set lights = Range("C2:C4").FormatConditions.AddIconSetCondition
        Set lights.IconSet = ThisWorkbook.IconSets(xl3TrafficLights1)
        Set icon = .SortFields.Add(Range("C2:C4"), xlSortOnIcon)
        .SetRange Range("C1:C4")
        On Error Resume Next
        .Apply
        Debug.Print Err.Number, Range("C2").Value2
        On Error GoTo 0
        icon.SetIcon ThisWorkbook.IconSets(xl3TrafficLights1).Item(3)
        .Apply
        Debug.Print Range("C2").Value2, Range("C3").Value2, Range("C4").Value2
    End With
End Sub
"#;
        let result =
            run_workbook_macro(&mut document, sheet, source, "SortByAppearance", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["True\t2\t255", "3\t8\t1\t9", "1004\t10", "90\t10\t50",]
        );
        assert_eq!(document.undo_len(), 1);
        assert!(document.undo());
    }
}
