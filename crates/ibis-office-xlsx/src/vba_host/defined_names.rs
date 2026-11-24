// SPDX-License-Identifier: AGPL-3.0-only

use ibis_calc::formula::{
    Expr, SheetRef, formula_to_r1c1, parse, r1c1_reference_to_a1, sheet_prefix,
};
use ibis_doc_model::{DefinedName, SheetCommand, SlideId, Workbook, sheet::valid_defined_name};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{
    APPLICATION_OBJECT, MAX_RANGE_AREAS, MAX_RANGE_OBJECTS, RangeView, WORKBOOK_OBJECT,
    WORKSHEET_HANDLE_MASK, WorksheetHost, address_flag, corners, excel_index,
};

const WORKBOOK_NAMES: ObjectHandle = ObjectHandle(u64::MAX - 4);
const SHEET_NAMES_BASE: u64 = 1 << 59;
const NAME_BASE: u64 = 1 << 58;

#[derive(Clone, PartialEq, Eq, PartialOrd, Ord)]
pub(super) struct NameKey {
    sheet: Option<String>,
    name: String,
}

impl NameKey {
    fn new(book: &Workbook, entry: &DefinedName) -> Option<Self> {
        let sheet = match entry.sheet {
            Some(index) => Some(book.sheets.get(index)?.name.to_lowercase()),
            None => None,
        };
        Some(Self {
            sheet,
            name: entry.name.to_lowercase(),
        })
    }

    fn entry<'a>(&self, book: &'a Workbook) -> Option<&'a DefinedName> {
        let sheet = match &self.sheet {
            Some(name) => Some(book.sheet_index(name)?),
            None => None,
        };
        book.names
            .iter()
            .find(|entry| entry.sheet == sheet && entry.name.to_lowercase() == self.name)
    }
}

fn qualified_name(book: &Workbook, name: &DefinedName) -> String {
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

fn unknown_name() -> HostError {
    HostError::new(1004, "The workbook name was not found")
}

fn parse_definition(formula: &str) -> Result<Expr, ibis_calc::formula::parser::ParseError> {
    let formula = formula.trim().trim_start_matches('=');
    parse(formula).or_else(|_| parse(&format!("({formula})")))
}

fn absolute_r1c1_formula(formula: &str) -> Result<String, HostError> {
    let address = formula.trim().trim_start_matches('=');
    r1c1_reference_to_a1(address, None)
        .ok_or_else(|| HostError::new(1004, "Defined names require an absolute R1C1 reference"))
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
        let mut entries = book
            .names
            .iter()
            .filter(|entry| scope.is_none() || scope == entry.sheet)
            .take(MAX_RANGE_OBJECTS + 1)
            .collect::<Vec<_>>();
        if entries.len() > MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "Too many workbook names"));
        }
        entries.sort_by_cached_key(|entry| qualified_name(book, entry).to_lowercase());
        Ok((book, entries))
    }

    fn name_scope_index(&self, sheet: Option<SlideId>) -> Result<Option<usize>, HostError> {
        let book = self.name_book()?;
        sheet
            .map(|sheet| {
                book.sheets
                    .iter()
                    .position(|entry| entry.slide == Some(sheet))
                    .ok_or_else(unknown_name)
            })
            .transpose()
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
                let (book, entries) = self.names_entries(sheet)?;
                let entry = match index {
                    Value::Text(text) => {
                        let text = text.to_lowercase();
                        entries.into_iter().find(|entry| {
                            qualified_name(book, entry).to_lowercase() == text
                                || sheet.is_some() && entry.name.to_lowercase() == text
                        })
                    }
                    value => entries
                        .get(excel_index(value, MAX_RANGE_OBJECTS as u32 - 1)? as usize)
                        .copied(),
                }
                .ok_or_else(unknown_name)?;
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
        if [3, 4, 5, 7, 8, 10]
            .into_iter()
            .any(|index| argument(index).is_some())
        {
            return Err(HostError::new(
                445,
                "Unsupported Names.Add macro or localized formula metadata",
            ));
        }
        let name = argument(0)
            .or_else(|| argument(6))
            .ok_or_else(|| HostError::new(449, "Names.Add requires Name or NameLocal"))?;
        let Value::Text(name) = name else {
            return Err(HostError::new(13, "Names.Add requires a text name"));
        };
        if !valid_defined_name(name) {
            return Err(HostError::new(1004, "Invalid workbook name"));
        }
        let formula = match (argument(1), argument(9)) {
            (Some(Value::Text(formula)), None) => formula.clone(),
            (None, Some(Value::Text(formula))) => absolute_r1c1_formula(formula)?,
            (None, None) => {
                return Err(HostError::new(
                    449,
                    "Names.Add requires a reference formula",
                ));
            }
            (Some(_), Some(_)) => return Err(HostError::new(1004, "Supply one reference formula")),
            _ => {
                return Err(HostError::new(
                    13,
                    "Names.Add requires a text reference formula",
                ));
            }
        };
        let visible = address_flag(argument(2), true)?;
        let sheet = self.name_scope_index(sheet)?;
        let book = self.name_book()?;
        let key = NameKey {
            sheet: sheet.map(|index| book.sheets[index].name.to_lowercase()),
            name: name.to_lowercase(),
        };
        if self.ranges.names.len() == MAX_RANGE_OBJECTS
            && !self.ranges.name_handles.contains_key(&key)
        {
            return Err(HostError::new(28, "VBA name object limit exceeded"));
        }
        self.write_name(name.clone(), sheet, Some(formula), Some(visible))?;
        self.register_name(key)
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
            "refersto" | "value" => Some(Value::Text(format!("={}", entry.formula))),
            "referstor1c1" => {
                parse_definition(&entry.formula)
                    .map_err(|_| HostError::new(1004, "Invalid defined name formula"))?;
                let formula = formula_to_r1c1(&entry.formula, None).ok_or_else(|| {
                    HostError::new(1004, "Relative defined names require an active cell")
                })?;
                Some(Value::Text(format!("={formula}")))
            }
            "visible" => Some(Value::Boolean(!entry.hidden)),
            "application" => Some(Value::Object(APPLICATION_OBJECT)),
            "parent" => {
                let sheet = entry.sheet.and_then(|index| book.sheets.get(index)?.slide);
                Some(Value::Object(sheet.map_or(WORKBOOK_OBJECT, |sheet| {
                    self.worksheet_object(sheet)
                })))
            }
            "delete" => {
                self.write_name(entry.name.clone(), entry.sheet, None, None)?;
                Some(Value::Empty)
            }
            "referstorange" => {
                let (sheet, areas) = self.resolve_name_range(book, entry, self.worksheet)?;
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
        if !matches!(property, "refersto" | "referstor1c1" | "value" | "visible")
            || !args.is_empty()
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
        let formula = if property == "referstor1c1" {
            absolute_r1c1_formula(&formula)?
        } else {
            formula
        };
        self.write_name(entry.name.clone(), entry.sheet, Some(formula), None)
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

    fn resolve_name_range(
        &self,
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
            .and_then(|index| book.sheets.get(index)?.slide)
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
                        .and_then(|index| book.sheets[index].slide)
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

    pub(super) fn defined_range(
        &self,
        name: &str,
    ) -> Result<Option<(SlideId, Vec<ibis_doc_model::CellRange>)>, HostError> {
        self.defined_range_on(self.worksheet, name)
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
            .position(|entry| entry.slide == Some(worksheet));
        let name = name.trim().to_lowercase();
        let entry = book
            .names
            .iter()
            .filter(|entry| {
                entry.name.to_lowercase() == name && (entry.sheet.is_none() || entry.sheet == scope)
            })
            .max_by_key(|entry| entry.sheet.is_some());
        entry
            .map(|entry| self.resolve_name_range(book, entry, worksheet))
            .transpose()
    }
}
