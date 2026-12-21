// SPDX-License-Identifier: AGPL-3.0-only

use ibis_calc::formula::{
    Expr, SheetRef, formula_from_r1c1, formula_to_r1c1, parse, r1c1_reference_to_a1, sheet_prefix,
};
use ibis_doc_model::{CellInput, CellValue, DefinedName, SheetCommand, SlideId, Workbook, sheet::valid_defined_name};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, MAX_RANGE_AREAS, MAX_RANGE_OBJECTS, RangeObject, RangeView, WORKBOOK_NAMES,
    WORKBOOK_OBJECT, WORKSHEET_HANDLE_MASK, WorksheetHost, address_flag, corners, excel_index,
    formula_local::Separators,
};

const SHEET_NAMES_BASE: u64 = 1 << 59;
const NAME_BASE: u64 = 1 << 58;

#[derive(Clone, PartialEq, Eq, PartialOrd, Ord)]
enum NameScope {
    Worksheet(SlideId),
    OtherSheet(String),
}

impl NameScope {
    fn from_sheet(sheet: &ibis_doc_model::WorkbookSheet) -> Self {
        sheet.worksheet_id().map_or_else(
            || Self::OtherSheet(sheet.name.to_lowercase()),
            Self::Worksheet,
        )
    }

    fn index(&self, book: &Workbook) -> Option<usize> {
        match self {
            Self::Worksheet(id) => book.sheets.iter().position(|entry| entry.worksheet_id() == Some(*id)),
            Self::OtherSheet(name) => book.sheet_index(name),
        }
    }
}

#[derive(Clone, PartialEq, Eq, PartialOrd, Ord)]
pub(super) struct NameKey {
    sheet: Option<NameScope>,
    name: String,
}

impl NameKey {
    fn new(book: &Workbook, entry: &DefinedName) -> Option<Self> {
        let sheet = match entry.sheet {
            Some(index) => Some(NameScope::from_sheet(book.sheets.get(index)?)),
            None => None,
        };
        Some(Self {
            sheet,
            name: entry.name.to_lowercase(),
        })
    }

    fn entry<'a>(&self, book: &'a Workbook) -> Option<&'a DefinedName> {
        let sheet = match &self.sheet {
            Some(scope) => Some(scope.index(book)?),
            None => None,
        };
        book.names
            .iter()
            .find(|entry| entry.sheet == sheet && entry.name.to_lowercase() == self.name)
    }
}

pub(super) fn qualified_name(book: &Workbook, name: &DefinedName) -> String {
    match name.sheet.and_then(|index| book.sheets.get(index)) {
        Some(sheet) => format!(
            "{}{}",
            sheet_prefix(&SheetRef {
                first: sheet.name.clone(),
                last: None,
                book: None,
                path: None
            }),
            name.name
        ),
        None => name.name.clone(),
    }
}

pub(super) fn unknown_name() -> HostError {
    HostError::new(1004, "The workbook name was not found")
}

fn scoped_name<'a>(
    book: &Workbook,
    scope: Option<usize>,
    text: &'a str,
) -> Option<(Option<usize>, &'a str)> {
    let Some((prefix, name)) = text.rsplit_once('!') else {
        return Some((scope, text));
    };
    let Expr::Name {
        sheet: Some(sheet), ..
    } = parse(&format!("{prefix}!DefinedName")).ok()?
    else {
        return None;
    };
    if sheet.book.is_some() || sheet.path.is_some() || sheet.last.is_some() {
        return None;
    }
    let index = book.sheet_index(&sheet.first)?;
    if scope.is_some_and(|scope| scope != index) {
        return None;
    }
    Some((Some(index), name))
}

pub(super) fn names_indices(book: &Workbook, scope: Option<usize>) -> Result<Vec<usize>, HostError> {
    let mut indices = book.names.iter().enumerate()
        .filter_map(|(index, entry)| (scope.is_none() || scope == entry.sheet).then_some(index))
        .take(MAX_RANGE_OBJECTS + 1)
        .collect::<Vec<_>>();
    if indices.len() > MAX_RANGE_OBJECTS {
        return Err(HostError::new(28, "Too many workbook names"));
    }
    indices.sort_by_cached_key(|&index| qualified_name(book, &book.names[index]).to_lowercase());
    Ok(indices)
}

pub(super) fn name_item(book: &Workbook, scope: Option<usize>, selector: &Value) -> Result<usize, HostError> {
    let indices = names_indices(book, scope)?;
    let index = match selector {
        Value::Text(text) => {
            let (scope, name) = scoped_name(book, scope, text).ok_or_else(unknown_name)?;
            let name = name.to_lowercase();
            indices.into_iter().find(|&index| {
                let entry = &book.names[index];
                entry.sheet == scope && entry.name.to_lowercase() == name
            })
        }
        value => indices
            .get(excel_index(value, MAX_RANGE_OBJECTS as u32 - 1)? as usize)
            .copied(),
    };
    index.ok_or_else(unknown_name)
}

pub(super) fn range_name_in_scope<'a>(book: &'a Workbook, scope: Option<usize>, name: &str) -> Option<&'a DefinedName> {
    let name = name.trim().to_lowercase();
    book.names.iter()
        .filter(|entry| entry.name.to_lowercase() == name && (entry.sheet.is_none() || entry.sheet == scope))
        .max_by_key(|entry| entry.sheet.is_some())
}

fn parse_definition(formula: &str) -> Result<Expr, ibis_calc::formula::parser::ParseError> {
    let formula = formula.trim().trim_start_matches('=');
    parse(formula).or_else(|_| parse(&format!("({formula})")))
}

pub(super) fn name_formula(entry: &DefinedName, property: &str, separators: Option<Separators>) -> Result<Value, HostError> {
    let r1c1 = matches!(property, "referstor1c1" | "referstor1c1local");
    let formula = if r1c1 {
        parse_definition(&entry.formula)
            .map_err(|_| HostError::new(1004, "Invalid defined name formula"))?;
        let reference = formula_to_r1c1(&entry.formula, None).ok_or_else(|| {
            HostError::new(1004, "Relative defined names require an active cell")
        })?;
        format!("={reference}")
    } else {
        format!("={}", entry.formula)
    };
    Ok(Value::Text(match separators {
        Some(separators) => separators.localize_references(formula, r1c1),
        None => formula,
    }))
}

fn absolute_r1c1_formula(formula: &str) -> Result<String, HostError> {
    let formula = formula.trim().trim_start_matches('=');
    if let Some(reference) = r1c1_reference_to_a1(formula, None) {
        return Ok(reference);
    }
    let converted = formula_from_r1c1(formula, (0, 0))
        .filter(|converted| formula_to_r1c1(converted, None).is_some())
        .ok_or_else(|| HostError::new(1004, "Defined names require absolute R1C1 references"))?;
    Ok(converted)
}

pub(super) fn resolve_name_range(
    book: &Workbook,
    entry: &DefinedName,
    worksheet: SlideId,
) -> Result<(SlideId, Vec<ibis_doc_model::CellRange>), HostError> {
    let invalid = || {
        HostError::new(
            1004,
            "The name does not refer to an absolute range in this workbook",
        )
    };
    let root = parse_definition(&entry.formula).map_err(|_| invalid())?;
    let parts = match root {
        Expr::Union(parts) => parts,
        expr => vec![expr],
    };
    if parts.is_empty() || parts.len() > MAX_RANGE_AREAS {
        return Err(invalid());
    }
    let context = entry
        .sheet
        .and_then(|index| book.sheets.get(index)?.worksheet_id())
        .unwrap_or(worksheet);
    let mut worksheet = None;
    let mut areas = Vec::with_capacity(parts.len());
    for part in parts {
        let Expr::Ref(reference) = part else {
            return Err(invalid());
        };
        let (start, end) = (reference.start, reference.end);
        if !(reference.whole_columns || start.row_fixed && end.row_fixed)
            || !(reference.whole_rows || start.column_fixed && end.column_fixed)
        {
            return Err(invalid());
        }
        let sheet = match reference.sheet {
            None => context,
            Some(sheet)
                if sheet.last.is_none() && sheet.book.is_none() && sheet.path.is_none() =>
            {
                book.sheet_index(&sheet.first)
                    .and_then(|index| book.sheets[index].worksheet_id())
                    .ok_or_else(invalid)?
            }
            Some(_) => return Err(invalid()),
        };
        if worksheet.is_some_and(|previous| previous != sheet) {
            return Err(invalid());
        }
        worksheet = Some(sheet);
        areas.push(corners(
            start.row.min(end.row),
            start.column.min(end.column),
            start.row.max(end.row),
            start.column.max(end.column),
        ));
    }
    Ok((worksheet.ok_or_else(invalid)?, areas))
}

impl WorksheetHost<'_> {
    fn name_book(&self) -> Result<&Workbook, HostError> {
        self.staged
            .presentation()
            .workbook
            .as_deref()
            .ok_or_else(unknown_name)
    }

    pub(super) fn names_scope(&self, object: ObjectHandle) -> Option<Option<SlideId>> {
        if object == WORKBOOK_NAMES {
            return Some(None);
        }
        let index = usize::try_from(object.0.checked_sub(SHEET_NAMES_BASE)?).ok()?;
        self.ranges.sheets.get(index).copied().map(Some)
    }

    fn names_object(&mut self, sheet: Option<SlideId>) -> ObjectHandle {
        sheet.map_or(WORKBOOK_NAMES, |sheet| {
            let index = self.worksheet_object(sheet).0 - WORKSHEET_HANDLE_MASK;
            ObjectHandle(SHEET_NAMES_BASE + index)
        })
    }

    pub(super) fn name_key(&self, object: ObjectHandle) -> Option<&NameKey> {
        let index = usize::try_from(object.0.checked_sub(NAME_BASE)?).ok()?;
        self.ranges.names.get(index)
    }

    fn register_name(&mut self, key: NameKey) -> Result<Value, HostError> {
        if let Some(handle) = self.ranges.name_handles.get(&key) {
            return Ok(Value::Object(*handle));
        }
        if self.ranges.names.len() == MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "VBA name object limit exceeded"));
        }
        let handle = ObjectHandle(NAME_BASE + self.ranges.names.len() as u64);
        self.ranges.names.push(key.clone());
        self.ranges.name_handles.insert(key, handle);
        Ok(Value::Object(handle))
    }

    fn names_entries(
        &self,
        sheet: Option<SlideId>,
    ) -> Result<(&Workbook, Vec<&DefinedName>), HostError> {
        let book = self.name_book()?;
        let scope = self.name_scope_index(sheet)?;
        let entries = names_indices(book, scope)?.into_iter().map(|index| &book.names[index]).collect();
        Ok((book, entries))
    }

    fn name_scope_index(&self, sheet: Option<SlideId>) -> Result<Option<usize>, HostError> {
        let book = self.name_book()?;
        sheet
            .map(|sheet| {
                book.sheets
                    .iter()
                    .position(|entry| entry.worksheet_id() == Some(sheet))
                    .ok_or_else(unknown_name)
            })
            .transpose()
    }

    pub(super) fn create_range_names(
        &mut self,
        range: &RangeObject,
        args: &[Value],
    ) -> Result<(), HostError> {
        use crate::names::{LabelEdge, names_from_range};

        if args.len() > 4 {
            return Err(HostError::new(450, "Range.CreateNames takes at most four arguments"));
        }
        let [area] = range.areas.as_ref() else {
            return Err(HostError::new(1004, "Range.CreateNames requires a contiguous range"));
        };
        let edge_cells = 2 * ((area.last_row - area.first_row) + (area.last_column - area.first_column) + 2);
        if edge_cells > super::MAX_CELL_WRITES as u32 {
            return Err(HostError::new(28, "VBA name creation limit exceeded"));
        }
        let mut flags = [false; 4];
        for (value, flag) in args.iter().zip(&mut flags) {
            *flag = address_flag(Some(value), false)?;
        }
        let sheet = self.sheet(range.worksheet)?;
        let edges = if args.iter().all(|value| matches!(value, Value::Missing)) {
            vec![LabelEdge::guess(sheet, *area)]
        } else {
            LabelEdge::from_options(flags)
        };
        let book = self.name_book()?;
        let index = self.name_scope_index(Some(range.worksheet))?.ok_or_else(unknown_name)?;
        let commands = names_from_range(sheet, &book.sheets[index].name, *area, &edges);
        if commands.is_empty() {
            return Err(HostError::new(1004, "The range did not contain usable labels and data cells"));
        }
        let (result, recalculated) = ibis_doc_model::sheet_command::observe_sheet_calculations(|| {
            self.staged.execute(commands.clone())
        });
        result.map_err(|error| HostError::new(1004, error.to_string()))?;
        self.commands.extend(commands);
        for sheet in recalculated {
            self.queue_calculation(sheet)?;
        }
        Ok(())
    }

    pub(super) fn list_range_names(
        &mut self,
        range: &RangeObject,
        args: &[Value],
    ) -> Result<(), HostError> {
        if !args.is_empty() {
            return Err(HostError::new(450, "Range.ListNames takes no arguments"));
        }
        let book = self.name_book()?;
        let scope = self.name_scope_index(Some(range.worksheet))?;
        let entries = names_indices(book, None)?.into_iter().map(|index| &book.names[index])
            .filter(|entry| !entry.hidden && (entry.sheet.is_none() || entry.sheet == scope))
            .map(|entry| [qualified_name(book, entry), format!("={}", entry.formula)])
            .collect::<Vec<_>>();
        if entries.is_empty() {
            return Ok(());
        }
        let first = range.areas.first().ok_or_else(unknown_name)?;
        let (row, column) = (first.first_row, first.first_column);
        let last_row = super::bounded_coordinate(i64::from(row) + entries.len() as i64 - 1, super::MAX_ROW)?;
        let last_column = super::bounded_coordinate(i64::from(column) + 1, super::MAX_COLUMN)?;
        let target = corners(row, column, last_row, last_column);
        self.write_range(range.worksheet, &[target], |_, r, c, _| {
            let text = &entries[(r - row) as usize][(c - column) as usize];
            Ok((CellInput::Value(CellValue::Text(text.as_str().into())), None))
        })
    }

    pub(super) fn names(
        &mut self,
        sheet: Option<SlideId>,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if args.is_empty() {
            return Ok(Some(Value::Object(self.names_object(sheet))));
        }
        self.names_member(sheet, "item", args)
    }

    pub(super) fn names_member(
        &mut self,
        sheet: Option<SlideId>,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        match (name, args) {
            ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
            ("parent", []) => Ok(Some(Value::Object(
                sheet.map_or(WORKBOOK_OBJECT, |sheet| self.worksheet_object(sheet)),
            ))),
            ("count", []) => Ok(Some(Value::Long(self.names_entries(sheet)?.1.len() as i32))),
            ("item", [] | [Value::Missing]) => {
                Err(HostError::new(449, "Names.Item requires Index"))
            }
            ("item", [index]) => {
                let book = self.name_book()?;
                let index = name_item(book, self.name_scope_index(sheet)?, index)?;
                let entry = &book.names[index];
                let key = NameKey::new(book, entry).ok_or_else(unknown_name)?;
                self.register_name(key).map(Some)
            }
            ("add", args) => self.add_name(sheet, args).map(Some),
            ("item" | "count", _) => Err(HostError::new(450, "Invalid Names arguments")),
            _ => Ok(None),
        }
    }

    fn add_name(&mut self, sheet: Option<SlideId>, args: &[Value]) -> Result<Value, HostError> {
        if args.len() > 11 {
            return Err(HostError::new(450, "Invalid Names.Add arguments"));
        }
        let argument = |index: usize| {
            args.get(index)
                .filter(|value| !matches!(value, Value::Missing))
        };
        if [3, 4, 5, 8]
            .into_iter()
            .any(|index| argument(index).is_some())
        {
            return Err(HostError::new(
                445,
                "Unsupported Names.Add macro metadata",
            ));
        }
        let name = argument(0)
            .or_else(|| argument(6))
            .ok_or_else(|| HostError::new(449, "Names.Add requires Name or NameLocal"))?;
        let Value::Text(name) = name else {
            return Err(HostError::new(13, "Names.Add requires a text name"));
        };
        let scope = self.name_scope_index(sheet)?;
        let book = self.name_book()?;
        let invalid_name = || HostError::new(1004, "Invalid workbook name");
        let (sheet, name) = scoped_name(book, scope, name).ok_or_else(invalid_name)?;
        if !valid_defined_name(name) {
            return Err(invalid_name());
        }
        let mut references = [1, 7, 9, 10]
            .into_iter()
            .filter_map(|index| argument(index).map(|value| (index, value)));
        let (position, formula) = references.next().ok_or_else(|| {
            HostError::new(449, "Names.Add requires a reference formula")
        })?;
        if references.next().is_some() {
            return Err(HostError::new(1004, "Supply one reference formula"));
        }
        let Value::Text(formula) = formula else {
            return Err(HostError::new(13, "Names.Add requires a text reference formula"));
        };
        let formula = match position {
            7 => Separators::for_host(self).invariant(formula.clone()),
            9 => absolute_r1c1_formula(formula)?,
            10 => absolute_r1c1_formula(&Separators::for_host(self).invariant_references(formula.clone(), true))?,
            _ => formula.clone(),
        };
        let visible = address_flag(argument(2), true)?;
        let key = NameKey {
            sheet: sheet.map(|index| NameScope::from_sheet(&book.sheets[index])),
            name: name.to_lowercase(),
        };
        if self.ranges.names.len() == MAX_RANGE_OBJECTS
            && !self.ranges.name_handles.contains_key(&key)
        {
            return Err(HostError::new(28, "VBA name object limit exceeded"));
        }
        self.write_name(name.to_owned(), sheet, Some(formula), Some(visible))?;
        self.register_name(key)
    }

    pub(super) fn range_name(&mut self, range: &RangeObject, args: &[Value]) -> Result<Value, HostError> {
        if !args.is_empty() {
            return Err(HostError::new(450, "Range.Name takes no arguments"));
        }
        let (book, entries) = self.names_entries(None)?;
        let scope = self.name_scope_index(Some(range.worksheet))?;
        let entry = entries.into_iter()
            .filter(|entry| entry.sheet.is_none() || entry.sheet == scope)
            .filter(|entry| {
                resolve_name_range(book, entry, range.worksheet).is_ok_and(|(sheet, areas)| {
                    sheet == range.worksheet && areas.as_slice() == range.areas.as_ref()
                })
            })
            .min_by_key(|entry| entry.sheet != scope)
            .ok_or_else(unknown_name)?;
        let key = NameKey::new(book, entry).ok_or_else(unknown_name)?;
        self.register_name(key)
    }

    pub(super) fn set_range_name(
        &mut self,
        range: &RangeObject,
        args: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !args.is_empty() {
            return Err(HostError::new(450, "Range.Name takes no arguments"));
        }
        let Some(index) = self.name_scope_index(Some(range.worksheet))? else {
            return Err(unknown_name());
        };
        let book = self.name_book()?;
        let qualifier = ibis_formats::quote_sheet(&book.sheets[index].name);
        let formula = range.areas.iter().copied()
            .map(|area| ibis_formats::format_ref(&qualifier, area))
            .collect::<Vec<_>>()
            .join(",");
        self.add_name(None, &[value, Value::Text(formula)]).map(|_| ())
    }

    pub(super) fn enumerate_names(
        &mut self,
        sheet: Option<SlideId>,
    ) -> Result<Option<Vec<Value>>, HostError> {
        let (book, entries) = self.names_entries(sheet)?;
        let keys = entries
            .into_iter()
            .map(|entry| NameKey::new(book, entry).ok_or_else(unknown_name))
            .collect::<Result<Vec<_>, _>>()?;
        keys.into_iter()
            .map(|key| self.register_name(key))
            .collect::<Result<Vec<_>, _>>()
            .map(Some)
    }

    pub(super) fn name_member(
        &mut self,
        object: ObjectHandle,
        name: &str,
        args: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if !args.is_empty() {
            return Err(HostError::new(450, "Name properties take no arguments"));
        }
        let book = self.name_book()?;
        let entry = self
            .name_key(object)
            .and_then(|key| key.entry(book))
            .ok_or_else(unknown_name)?;
        Ok(match name {
            "name" | "namelocal" => Some(Value::Text(qualified_name(book, entry))),
            "refersto" | "value" | "referstolocal" | "referstor1c1" | "referstor1c1local" => {
                let separators = name.ends_with("local").then(|| Separators::for_host(self));
                Some(name_formula(entry, name, separators)?)
            }
            "visible" => Some(Value::Boolean(!entry.hidden)),
            "application" => Some(Value::Object(APPLICATION_OBJECT)),
            "parent" => {
                let sheet = entry.sheet.and_then(|index| book.sheets.get(index)?.worksheet_id());
                Some(Value::Object(sheet.map_or(WORKBOOK_OBJECT, |sheet| {
                    self.worksheet_object(sheet)
                })))
            }
            "delete" => {
                self.write_name(entry.name.clone(), entry.sheet, None, None)?;
                Some(Value::Empty)
            }
            "referstorange" => {
                let (sheet, areas) = resolve_name_range(book, entry, self.worksheet)?;
                return self.register_range(sheet, areas.into(), RangeView::Cells);
            }
            _ => None,
        })
    }

    pub(super) fn set_name_member(
        &mut self,
        object: ObjectHandle,
        property: &str,
        args: &[Value],
        value: Value,
    ) -> Result<(), HostError> {
        if !matches!(
            property,
            "name" | "namelocal" | "refersto" | "referstolocal"
                | "referstor1c1" | "referstor1c1local" | "value" | "visible"
        ) || !args.is_empty()
        {
            return Err(HostError::new(
                438,
                "Name property is unavailable for assignment",
            ));
        }
        let entry = self
            .name_key(object)
            .and_then(|key| key.entry(self.name_book().ok()?))
            .ok_or_else(unknown_name)?;
        if matches!(property, "name" | "namelocal") {
            let Value::Text(new) = value else {
                return Err(HostError::new(13, "Name.Name requires a string"));
            };
            let book = self.name_book()?;
            let (_, new) = scoped_name(book, entry.sheet, new.trim())
                .filter(|(sheet, _)| *sheet == entry.sheet)
                .ok_or_else(|| {
                    HostError::new(1004, "A rename must retain the name's existing scope")
                })?;
            return self.rename_defined_name(object, entry.name.clone(), entry.sheet, new);
        }
        if property == "visible" {
            let visible = address_flag(Some(&value), true)?;
            return self.write_name(
                entry.name.clone(),
                entry.sheet,
                Some(entry.formula.clone()),
                Some(visible),
            );
        }
        let Value::Text(formula) = value else {
            return Err(HostError::new(
                13,
                "Name.RefersTo requires a formula string",
            ));
        };
        let formula = if matches!(property, "referstolocal" | "referstor1c1local") {
            Separators::for_host(self).invariant_references(formula, property == "referstor1c1local")
        } else {
            formula
        };
        let formula = if matches!(property, "referstor1c1" | "referstor1c1local") {
            absolute_r1c1_formula(&formula)?
        } else {
            formula
        };
        self.write_name(entry.name.clone(), entry.sheet, Some(formula), None)
    }

    fn rename_defined_name(
        &mut self,
        object: ObjectHandle,
        name: String,
        sheet: Option<usize>,
        new: &str,
    ) -> Result<(), HostError> {
        if self.writes >= super::MAX_CELL_WRITES {
            return Err(HostError::new(28, "VBA write limit exceeded"));
        }
        let index = (object.0 - NAME_BASE) as usize;
        let old_key = self.ranges.names[index].clone();
        self.execute_recalculating(SheetCommand::RenameName {
            name,
            sheet,
            new: new.to_owned(),
        })?;
        self.writes += 1;
        let key = NameKey {
            sheet: old_key.sheet.clone(),
            name: new.to_lowercase(),
        };
        self.ranges.name_handles.remove(&old_key);
        self.ranges.names[index] = key.clone();
        self.ranges.name_handles.insert(key, object);
        Ok(())
    }

    fn write_name(
        &mut self,
        name: String,
        sheet: Option<usize>,
        formula: Option<String>,
        visible: Option<bool>,
    ) -> Result<(), HostError> {
        if self.writes == super::MAX_CELL_WRITES {
            return Err(HostError::new(28, "VBA write limit exceeded"));
        }
        if let Some(formula) = &formula {
            parse_definition(formula)
                .map_err(|_| HostError::new(1004, "Invalid defined name formula"))?;
        }
        let command = match (formula, visible) {
            (Some(formula), Some(visible)) => SheetCommand::SetNameWithVisibility {
                name,
                sheet,
                formula,
                visible,
            },
            (formula, _) => SheetCommand::SetName {
                name,
                sheet,
                formula,
            },
        };
        self.execute_recalculating(command)?;
        self.writes += 1;
        Ok(())
    }

    pub(super) fn defined_range_on(
        &self,
        worksheet: SlideId,
        name: &str,
    ) -> Result<Option<(SlideId, Vec<ibis_doc_model::CellRange>)>, HostError> {
        let Ok(book) = self.name_book() else {
            return Ok(None);
        };
        let scope = book
            .sheets
            .iter()
            .position(|entry| entry.worksheet_id() == Some(worksheet));
        range_name_in_scope(book, scope, name)
            .map(|entry| resolve_name_range(book, entry, worksheet))
            .transpose()
    }
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::{CellValue, Document};
    use ibis_formats::{Kind, blank_file, open};

    use super::super::{WorkbookEventRuntime, WorkbookExecution, WorkbookMacro, run_workbook_macro};

    #[test]
    fn vba_defined_names_round_trip_localized_formulas_in_both_notations() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Option Explicit
Sub DefineNames()
    Dim rates As Name, costs As Name
    Set rates = Names.Add(NameLocal:="Rates", RefersToLocal:="=SOMME(1,5;2,5)", Visible:=False)
    Set costs = Names.Add(Name:="Costs", RefersToR1C1Local:="=SUM(Sheet1!L1C1;1,5)")
    Debug.Print rates.RefersTo, rates.RefersToLocal, rates.Visible
    Debug.Print costs.RefersTo, costs.RefersToR1C1Local
    rates.RefersToLocal = "=MAX(5,25;3,5)"
    costs.RefersToR1C1Local = "=SOMME(Sheet1!L1C1;2,5)"
    Range("A1").Value2 = 10
    Range("B1").Formula = "=Rates+Costs"
    Debug.Print Range("B1").Value2
    On Error Resume Next
    costs.RefersToR1C1Local = "=SOMME(L[1]C;3,5)"
    Debug.Print Err.Number, costs.RefersToR1C1Local
    Err.Clear
    Names.Add Name:="OtherName", RefersTo:="=10", RefersToLocal:="=20"
    Debug.Print Err.Number, Names.Count
End Sub
Sub ReadBack()
    Debug.Print Names("Rates").RefersTo, Names("Costs").RefersTo, Range("B1").Value2
End Sub
"#;
        let mut runner = WorkbookMacro::load(source).unwrap();
        let mut runtime = WorkbookEventRuntime::default();
        runtime.set_regional_test_profile("fr-CA", true);
        let result = runtime.dispatch(
            &mut workbook,
            sheet,
            WorkbookExecution::Procedure {
                runner: &mut runner,
                procedure: "DefineNames",
                form: None,
                arguments: &mut [],
            },
            &mut Default::default(),
            None,
            &mut true,
        ).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "=SUM(1.5,2.5)\t=SOMME(1,5;2,5)\tFalse",
                "=SUM(Sheet1!$A$1,1.5)\t=SOMME(Sheet1!L1C1;1,5)",
                "17.75",
                "1004\t=SOMME(Sheet1!L1C1;2,5)",
                "1004\t2",
            ]
        );
        let saved = opened.source.save(workbook.presentation(), Default::default()).unwrap();
        let mut reloaded = Document::new(open(saved).unwrap().presentation);
        let sheet = reloaded.presentation().slides[0].id;
        let result = run_workbook_macro(&mut reloaded, sheet, source, "ReadBack", &[]).unwrap();
        assert_eq!(result.immediate_output, ["=MAX(5.25,3.5)\t=SUM(Sheet1!$A$1,2.5)\t17.75"]);
        assert_eq!(workbook.undo_len(), 1);
        assert!(workbook.undo());
    }

    #[test]
    fn vba_renaming_a_defined_name_preserves_its_handle_and_the_formulas_using_it() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub Prepare()
    Dim price As Name
    Set price = ThisWorkbook.Names.Add("UnitPrice", "=6", False)
    ThisWorkbook.Names.Add "Occupied", "=99"
    Range("A1").Formula = "=UnitPrice*7"
    Range("A2").Formula = "=LET(UnitPrice,5,UnitPrice)+UnitPrice"
End Sub
Sub RenameValues()
    Dim price As Name
    Set price = ThisWorkbook.Names("UnitPrice")
    price.Name = "UnitCost"
    Debug.Print price Is ThisWorkbook.Names("UnitCost"), price.Visible
    On Error Resume Next
    price.NameLocal = "Occupied"
    Debug.Print Err.Number, price.Name, Range("A1").Value2, Range("A2").Value2
End Sub
Sub ReadBack()
    Debug.Print ThisWorkbook.Names("UnitCost").Visible, Range("A1").Formula, Range("A1").Value2
End Sub
"#;
        run_workbook_macro(&mut workbook, sheet, source, "Prepare", &[]).unwrap();
        let saved = opened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let reopened = open(saved).unwrap();
        let mut workbook = Document::new(reopened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let result = run_workbook_macro(&mut workbook, sheet, source, "RenameValues", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["True\tFalse", "1004\tUnitCost\t42\t11"]
        );
        assert!(workbook.undo());
        assert!(
            workbook
                .presentation()
                .workbook
                .as_ref()
                .unwrap()
                .names
                .iter()
                .any(|name| name.name == "UnitPrice")
        );
        assert!(workbook.redo());
        let bytes = reopened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let mut workbook = Document::new(open(bytes).unwrap().presentation);
        let sheet = workbook.presentation().slides[0].id;
        let result = run_workbook_macro(&mut workbook, sheet, source, "ReadBack", &[]).unwrap();
        assert_eq!(result.immediate_output, ["False\t=UnitCost*7\t42"]);
    }

    #[test]
    fn vba_defined_names_accept_absolute_r1c1_formulas_across_save_and_reload() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub Configure()
    Range("A1").Value = 3
    Range("A2").Value = 5
    Dim total As Name
    Set total = Names.Add(Name:="YearTotal", RefersToR1C1:="=SUM(Sheet1!R1C1:R2C1)")
    Debug.Print total.RefersTo, total.RefersToR1C1
    total.RefersToR1C1 = "=SUM(Sheet1!R1C1:R2C1)+2"
    Range("B1").Formula = "=YearTotal"
    On Error Resume Next
    total.RefersToR1C1 = "=SUM(R[1]C[1])"
    Debug.Print Err.Number
End Sub
Sub CheckResult()
    Debug.Print Names("YearTotal").RefersToR1C1, Range("B1").Value
End Sub
"#;
        let configure = run_workbook_macro(&mut workbook, sheet, source, "Configure", &[]).unwrap();
        assert_eq!(
            configure.immediate_output,
            ["=SUM(Sheet1!$A$1:$A$2)\t=SUM(Sheet1!R1C1:R2C1)", "1004"]
        );
        let check = |workbook: &mut Document| {
            let sheet = workbook.presentation().slides[0].id;
            let result = run_workbook_macro(workbook, sheet, source, "CheckResult", &[]).unwrap();
            assert_eq!(result.immediate_output, ["=SUM(Sheet1!R1C1:R2C1)+2\t10"]);
        };
        check(&mut workbook);
        assert_eq!(workbook.undo_len(), 1);
        let bytes = opened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        check(&mut Document::new(open(bytes).unwrap().presentation));
    }

    #[test]
    fn vba_names_resolve_hidden_worksheet_ranges_and_local_scope_after_save() {
        let opened = ibis_formats::open(ibis_formats::blank_file(ibis_formats::Kind::Workbook).unwrap())
            .unwrap();
        let mut document = Document::new(opened.presentation);
        let active = document.presentation().slides[0].id;
        let source = r#"
Sub NameHiddenRange()
    Dim hidden As Worksheet, local As Name
    Set hidden = Worksheets.Add(After:=Worksheets(1))
    hidden.Name = "Name Test"
    hidden.Visible = xlSheetVeryHidden
    hidden.Range("B2:C3").Name = "GlobalRange"
    hidden.Range("B2:C3").Name = "'Name Test'!LocalRange"
    hidden.Range("A1,E4").Name = "MultipleAreas"
    Set local = hidden.Names("LocalRange")
    hidden.Name = "Named Sheet"
    Debug.Print local.Name, local Is hidden.Names("LocalRange")
    CheckHiddenNames
End Sub
Sub CheckHiddenNames()
    Dim hidden As Worksheet, local As Name
    Set hidden = Worksheets("Named Sheet")
    Set local = hidden.Range("B2:C3").Name
    Debug.Print hidden.Visible, hidden.Names.Count, local.Name
    Debug.Print local Is hidden.Names("LocalRange"), local.Parent Is hidden
    Debug.Print ThisWorkbook.Names("GlobalRange").RefersToRange.Parent Is hidden
    Debug.Print hidden.Range("LocalRange").Address, hidden.Range("MultipleAreas").Areas.Count
    On Error Resume Next
    Debug.Print hidden.Range("D1").Name
    Debug.Print Err.Number
End Sub
"#;
        let expected = [
            "2\t1\t'Named Sheet'!LocalRange", "True\tTrue", "True", "$B$2:$C$3\t2", "1004",
        ];
        let result = run_workbook_macro(&mut document, active, source, "NameHiddenRange", &[]).unwrap();
        assert_eq!(result.immediate_output[0], "'Named Sheet'!LocalRange\tTrue");
        assert_eq!(result.immediate_output[1..], expected);
        let saved = opened.source.save(document.presentation(), Default::default()).unwrap();
        let reopened = ibis_formats::open(saved).unwrap();
        let mut document = Document::new(reopened.presentation);
        let active = document.presentation().slides[0].id;
        let result = run_workbook_macro(&mut document, active, source, "CheckHiddenNames", &[]).unwrap();
        assert_eq!(result.immediate_output, expected);
    }

    #[test]
    fn vba_range_create_names_uses_four_edges_and_guesses_a_header() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(opened.presentation);
        let worksheet = document.presentation().slides[0].id;
        let code = r#"
Sub CreateLabels()
    Range("B1").Value2 = "Gross Profit"
    Range("A2").Value2 = "January"
    Range("B4").Value2 = "Year End"
    Range("D3").Value2 = "Forecast"
    Range("A1:D4").CreateNames Left:=True, Bottom:=True, Right:=True, Top:=True
    Range("J5").Value2 = "Metric"
    Range("J6").Value2 = 44
    Range("J5:J6").CreateNames
    ShowLabels
End Sub

Sub ShowLabels()
    Debug.Print Range("Gross_Profit").Address
    Debug.Print Range("January").Address
    Debug.Print Range("Year_End").Address
    Debug.Print Range("Forecast").Address
    Debug.Print Range("Metric").Address
End Sub
"#;
        let run = run_workbook_macro(&mut document, worksheet, code, "CreateLabels", &[]).unwrap();
        let expected = ["$B$2:$B$3", "$B$2:$C$2", "$B$2:$B$3", "$B$3:$C$3", "$J$6"];
        assert_eq!(run.immediate_output, expected);
        let bytes = opened.source.save(document.presentation(), Default::default()).unwrap();
        let mut reopened = Document::new(open(bytes).unwrap().presentation);
        let worksheet = reopened.presentation().slides[0].id;
        let run = run_workbook_macro(&mut reopened, worksheet, code, "ShowLabels", &[]).unwrap();
        assert_eq!(run.immediate_output, expected);
        assert!(document.undo());
        assert!(document.presentation().workbook.as_ref().unwrap().names.is_empty());
    }

    #[test]
    fn vba_range_list_names_copies_visible_names_and_literal_definitions() {
        let mut document = Document::new(ibis_formats::blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub List()
    Dim other As Worksheet
    Set other = Worksheets.Add(After:=Worksheets(1))
    ThisWorkbook.Names.Add Name:="Alpha", RefersTo:="=42"
    ThisWorkbook.Names.Add Name:="Secret", RefersTo:="=3", Visible:=False
    other.Names.Add Name:="ForeignLocal", RefersTo:="=7"
    Worksheets(1).Names.Add Name:="OwnLocal", RefersTo:="=99"
    Worksheets(1).Range("D3,E10").ListNames
    On Error Resume Next
    Worksheets(1).Range("XFD1").ListNames
    Debug.Print Err.Number
End Sub
"#;
        let result = run_workbook_macro(&mut document, sheet, source, "List", &[]).unwrap();
        assert_eq!(result.immediate_output, ["1004"]);
        let sheet_model = ibis_doc_model::sheet_calc::sheet_of_slide(&document.presentation().slides[0]).unwrap();
        for (row, column, expected) in [(2, 3, "Alpha"), (2, 4, "=42"), (3, 3, "Sheet1!OwnLocal"), (3, 4, "=99")] {
            let cell = sheet_model.cell(row, column).unwrap();
            assert_eq!(cell.value, CellValue::Text(expected.into()));
            assert!(cell.formula.is_none());
        }
        assert!(sheet_model.cell(4, 3).is_none());
        assert!(sheet_model.cell(9, 4).is_none());
        assert!(document.undo());
        assert!(ibis_doc_model::sheet_calc::sheet_of_slide(&document.presentation().slides[0]).unwrap()
            .cell(2, 3).is_none());
    }

    #[test]
    fn vba_qualified_defined_names_preserve_local_scope_across_save_and_reload() {
        let opened = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut workbook = Document::new(opened.presentation);
        let sheet = workbook.presentation().slides[0].id;
        let source = r#"
Sub Configure()
    Dim localSheet As Worksheet, rate As Name
    Set localSheet = Worksheets.Add(After:=Worksheets(1))
    localSheet.Name = "March! O'Brien"
    ThisWorkbook.Names.Add Name:="TaxRate", RefersTo:="=Sheet1!$A$1"
    Set rate = ThisWorkbook.Names.Add(Name:="'March! O''Brien'!TaxRate", RefersTo:="='March! O''Brien'!$B$2")
    Debug.Print rate.Parent.Name
    On Error Resume Next
    Worksheets(1).Names.Add Name:="'March! O''Brien'!InvalidScope", RefersTo:="=1"
    Debug.Print Err.Number
    Err.Clear
    ThisWorkbook.Names.Add Name:="Missing!InvalidScope", RefersTo:="=1"
    Debug.Print Err.Number
    Err.Clear
    ThisWorkbook.Names.Add Name:="'[External.xlsx]Sheet1'!InvalidScope", RefersTo:="=1"
    Debug.Print Err.Number
End Sub
Sub ReadRates()
    Dim localSheet As Worksheet
    Set localSheet = Worksheets("March! O'Brien")
    Debug.Print ThisWorkbook.Names.Count, localSheet.Names.Count, Worksheets(1).Names.Count
    Debug.Print ThisWorkbook.Names("TaxRate").RefersToRange.Address
    Debug.Print ThisWorkbook.Names("'MARCH! O''BRIEN'!TAXRATE").RefersToRange.Address
    Debug.Print localSheet.Names("taxrate").Name, localSheet.Range("TaxRate").Address
    On Error Resume Next
    Debug.Print Worksheets(1).Names("'March! O''Brien'!TaxRate").Name
    Debug.Print Err.Number
End Sub
"#;
        let configured =
            run_workbook_macro(&mut workbook, sheet, source, "Configure", &[]).unwrap();
        assert_eq!(
            configured.immediate_output,
            ["March! O'Brien", "1004", "1004", "1004"]
        );
        let check = |workbook: &mut Document| {
            let sheet = workbook.presentation().slides[0].id;
            let result = run_workbook_macro(workbook, sheet, source, "ReadRates", &[]).unwrap();
            assert_eq!(
                result.immediate_output,
                [
                    "2\t1\t0",
                    "$A$1",
                    "$B$2",
                    "'March! O''Brien'!TaxRate\t$B$2",
                    "1004"
                ]
            );
        };
        check(&mut workbook);
        assert_eq!(workbook.undo_len(), 1);
        assert!(workbook.undo());
        assert!(
            workbook
                .presentation()
                .workbook
                .as_ref()
                .unwrap()
                .names
                .is_empty()
        );
        assert!(workbook.redo());

        let bytes = opened
            .source
            .save(workbook.presentation(), Default::default())
            .unwrap();
        let mut reloaded = Document::new(open(bytes).unwrap().presentation);
        check(&mut reloaded);
    }
}
