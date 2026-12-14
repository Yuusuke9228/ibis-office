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

impl WorksheetHost<'_> {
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
        if let Some(expr) = evaluate_expression(arguments)? {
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
