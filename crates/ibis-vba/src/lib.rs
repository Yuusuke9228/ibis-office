// SPDX-License-Identifier: AGPL-3.0-only

//! VBA language services for ibisOffice.

mod execute;
mod host;
mod like_pattern;
mod source;
mod syntax;
mod value;

pub use source::{SourceError, SourceRange, Token, TokenKind, tokenize};

pub use syntax::{Module, parse_module};

pub use execute::{
    AutomationClass, ClassObject, Evaluation, ExecutionTrace, RuntimeError, Session, TraceEvent,
    TraceKind,
};
pub use host::{Host, HostError, HostEvent, ObjectHandle};
pub use value::Value;

#[cfg(test)]
mod tests {
    use super::{Value, parse_module};

    #[test]
    fn binds_named_arguments_with_defaults_byref_and_source_evaluation_order() {
        let source = r#"
Option Explicit
Private log As String
Sub Main()
    Dim current As Long
    current = 10
    Call Bump(amount:=Probe("A"), target:=current)
    Bump target:=current
    Debug.Print current, log
    Debug.Print Combine(right:=Probe("B"), left:=Probe("C"))
    Debug.Print log
    On Error Resume Next
    Bump missing:=current
    Debug.Print Err.Number
End Sub
Sub Bump(target As Long, Optional ByVal amount As Long = 3)
    target = target + amount
End Sub
Function Combine(ByVal left As Long, ByVal right As Long) As Long
    Combine = left + right
End Function
Function Probe(ByVal marker As String) As Long
    log = log & marker
    Probe = 2
End Function
"#;
        let result = parse_module(source)
            .unwrap()
            .load()
            .unwrap()
            .invoke("Main", &[])
            .unwrap();
        assert_eq!(result.immediate_output, ["15\tA", "4", "ABC", "448"]);
    }

    #[test]
    fn raises_signed_custom_errors_and_exposes_their_details_to_the_caller() {
        let source = r#"
Option Explicit
Sub Main()
    On Error Resume Next
    Call Probe()
    Debug.Print Err.Number, Err.Source, Err.Description, Err.HelpFile, Err.HelpContext
    Err.Raise 514
    Debug.Print Err.Number, Err.Source, Err.Description, Err.HelpContext
    Err.Clear
    Err.Raise 28
    Debug.Print Err.Number, Err.Description, Err.HelpFile, Err.HelpContext
    Err.Clear
    Call Err.Raise(6, , "custom overflow")
    Debug.Print Err.Number, Err.Description
    Err.Clear
    Err.Raise 70000
    Debug.Print Err.Number
    Err.Clear
    Err.Raise Description:="named", Number:=516
    Debug.Print Err.Number, Err.Description
    Err.Raise Value:=1
    Debug.Print Err.Number
End Sub
Sub Probe()
    Err.Raise vbObjectError + 513, "Probe.Source", "invalid input", "probe.chm", 42
End Sub
"#;
        let result = parse_module(source)
            .unwrap()
            .load()
            .unwrap()
            .invoke("Main", &[])
            .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "-2147220991\tProbe.Source\tinvalid input\tprobe.chm\t42",
                "514\tProbe.Source\tinvalid input\t42",
                "28\tOut of stack space\t\t0",
                "6\tcustom overflow",
                "5",
                "516\tnamed",
                "448",
            ]
        );
    }

    #[test]
    fn like_matches_binary_patterns_and_reports_reached_invalid_patterns() {
        let source = r###"
Option Explicit
Option Compare Binary
Sub Main()
    Debug.Print "A2-日本" Like "[A-Z]#-?*"
    Debug.Print "a2" Like "[A-Z]#", "*" Like "[*]", "-" Like "[a-]"
    Debug.Print "" Like "[]", "abc" Like "*[]", "c" Like "[!a-b]"
    Debug.Print "prefix-suffix" Like "pre*fix*suff?x", "prefix" Like "*x."
    Debug.Print 42 Like "##", IsNull(Null Like "*")
    On Error Resume Next
    Debug.Print "A" Like "B[z-a]", Err.Number
    Debug.Print "B" Like "*[z-a]"
    Debug.Print Err.Number
    Err.Clear
    Debug.Print "B" Like "[B"
    Debug.Print Err.Number
End Sub
"###;
        let result = parse_module(source)
            .unwrap()
            .load()
            .unwrap()
            .invoke("Main", &[])
            .unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "True",
                "False\tTrue\tTrue",
                "True\tTrue\tTrue",
                "True\tFalse",
                "True\tTrue",
                "False\t0",
                "93",
                "93"
            ]
        );
        assert!(parse_module("Option Compare Binary\nOption Compare Binary\n").is_err());
        assert!(parse_module("Option Compare Text\n").is_err());
    }

    #[test]
    fn select_case_evaluates_once_and_short_circuits_matching_clauses() {
        let module = parse_module(
            r#"
Option Explicit
Private times As Long
Sub Main()
    Select Case Probe()
        Case Is < 0
            Debug.Print "negative"
        Case 0, 1 To 4, 1 / 0
            Dim hits As Long
            hits = hits + 1
            Select Case "pear"
                Case "orange" To "plum": Debug.Print "fruit"
                Case Else: Debug.Print "bad range"
            End Select
        Case Else: Debug.Print "bad case"
    End Select
    Select Case Null
        Case 1 / 0: Debug.Print "bad null case"
        Case Else: Debug.Print hits, times
    End Select
    Select Case 10
        Case >= 10: Debug.Print "comparison"
    End Select
End Sub
Function Probe() As Long
    times = times + 1
    Probe = 4
End Function
"#,
        )
        .unwrap();
        let result = module.load().unwrap().invoke("Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["fruit", "1\t1", "comparison"]);
    }

    #[test]
    fn select_case_propagates_loop_exits_and_rejects_misordered_case_else() {
        let module = parse_module(
            r#"
Sub Run()
    Do
        Select Case 1
            Case 1: Exit Do
        End Select
    Loop
    Debug.Print "exited"
End Sub
"#,
        )
        .unwrap();
        assert_eq!(
            module
                .load()
                .unwrap()
                .invoke("Run", &[])
                .unwrap()
                .immediate_output,
            ["exited"]
        );
        assert!(
            parse_module("Sub Run()\nSelect Case 1\nCase Else\nCase 1\nEnd Select\nEnd Sub")
                .is_err()
        );
    }

    #[test]
    fn binds_omitted_optional_parameters_without_aliasing_the_caller() {
        let module = parse_module(
            r#"
Sub Main()
    Dim actual As Long
    Debug.Print FormatProbe(, , "provided")
    Debug.Print FormatProbe(Empty, actual)
    Debug.Print actual
    Report , "provided"
End Sub
Function FormatProbe(Optional first As Variant, Optional number As Long = 40 + 2, Optional tail As String) As String
    FormatProbe = IsMissing(first) & "|" & number & "|" & tail
    number = 11
End Function
Sub Report(Optional value As Variant, Optional label As String)
    Debug.Print IsMissing(value), label
End Sub
Sub Invalid()
    ReportRequired
End Sub
Sub ReportRequired(value As Long)
End Sub
"#,
        )
        .unwrap();
        let mut session = module.load().unwrap();
        assert_eq!(
            session.invoke("Main", &[]).unwrap().immediate_output,
            ["True|42|provided", "False|0|", "11", "True\tprovided"]
        );
        assert_eq!(session.invoke("Invalid", &[]).unwrap_err().number, 449);
        assert!(parse_module("Sub Invalid(Optional a, required)\nEnd Sub").is_err());
        assert!(parse_module("Sub Invalid(Optional a = ActiveSheet)\nEnd Sub").is_err());
    }

    #[test]
    fn compares_equivalence_and_implication_with_vba_precedence_and_null_rules() {
        let project = parse_module(
            r#"
Sub Main()
    Debug.Print 10 Eqv 8, 8 Imp 10, False Imp False
    Debug.Print Null Eqv True, False Imp Null, Null Imp True
    Debug.Print True Imp Null, Null Imp False, Null Imp 5, 5 Imp Null
    Debug.Print False Imp True Eqv False, True Eqv True Xor True
    Debug.Print VarType(True Eqv 1), VarType(8& Imp 10)
End Sub
"#,
        )
        .unwrap();
        let result = project.load().unwrap().invoke("Main", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "-3\t-1\tTrue",
                "Null\tTrue\tTrue",
                "Null\tNull\t5\t-6",
                "True\tFalse",
                "2\t3"
            ],
        );
    }

    #[test]
    fn slices_vba_strings_with_one_based_offsets_and_optional_length() {
        let module = parse_module(
            r#"
Sub Main()
    Debug.Print Left("日本語", 2), Right("日本語", 2)
    Debug.Print VBA.Mid("日本語", 2), Mid("日本語", 2, 1)
    Debug.Print Left("abc", 0), Right("abc", 50), Mid("abc", 4)
    Debug.Print IsNull(Left(Null, 2)), Mid("A😀B", 2, 2)
    On Error Resume Next
    Debug.Print Mid("abc", 0)
    Debug.Print Err.Number
    Err.Clear
    Debug.Print Right("abc", -1)
    Debug.Print Err.Number
End Sub
"#,
        )
        .unwrap();
        let result = module.load().unwrap().invoke("Main", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["日本\t本語", "本語\t本", "\tabc\t", "True\t😀", "5", "5"]
        );
    }

    #[test]
    fn measures_vba_string_units_and_declared_numeric_storage() {
        let module = parse_module(
            r#"
Sub Main()
    Dim i As Integer, n As Long, d As Double, b As Boolean, v As Variant
    i = 123
    v = i
    Debug.Print Len(i), LenB(n), Len(d), Len(b), Len(v)
    Debug.Print Len("日本"), VBA.LenB("日本"), Len("A😀B"), LenB("A😀B")
    Debug.Print Len(Empty), IsNull(Len(Null)), VarType(Len("abc"))
End Sub
"#,
        )
        .unwrap();
        let result = module.load().unwrap().invoke("Main", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["2\t4\t8\t2\t3", "2\t4\t4\t8", "0\tTrue\t3",]
        );
    }

    #[test]
    fn rounds_vba_integral_parts_with_scalar_subtypes_and_errors() {
        let module = parse_module(
            r#"
Sub Main()
    Debug.Print Int(8.4), Int(-8.4), Fix(-8.4), VBA.Fix(Number:="-8.4")
    Debug.Print VarType(Int(1)), VarType(Fix(1&)), VarType(Int(1.5))
    Debug.Print Int(Empty), Fix(True), IsNull(Int(Null))
    On Error Resume Next
    Debug.Print Fix("invalid")
    Debug.Print Err.Number
End Sub
"#,
        )
        .unwrap();
        let result = module.load().unwrap().invoke("Main", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["8\t-9\t-8\t-8", "2\t3\t5", "0\t-1\tTrue", "13"]
        );
    }

    #[test]
    fn converts_vba_unicode_codes_and_reports_invalid_arguments() {
        let module = parse_module(
            r#"
Sub Main()
    Debug.Print AscW("日本"), VBA.ChrW(26085), AscW("😀")
    Debug.Print AscW(ChrW(-1)), AscW(ChrW(65535)), Len(ChrW(0))
    On Error Resume Next
    Debug.Print AscW("")
    Debug.Print Err.Number
    Debug.Print ChrW(65536)
    Debug.Print Err.Number
    Debug.Print AscW(Null)
    Debug.Print Err.Number
End Sub
"#,
        )
        .unwrap();
        let result = module.load().unwrap().invoke("Main", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["26085\t日\t-10179", "-1\t-1\t1", "5", "5", "94"]
        );
    }

    #[test]
    fn legacy_error_statement_evaluates_numbers_and_uses_active_handlers() {
        let module = parse_module(
            r#"
Sub Main()
    On Error GoTo recover
    Error (5 + 6)
    Exit Sub
recover:
    Debug.Print Err.Number, Err.Description
    Resume continued
continued:
    Debug.Print Err.Number
    On Error Resume Next
    Error 65536
    Debug.Print Err.Number
    Err.Clear
    Error 35
    Debug.Print Err.Number
End Sub
"#,
        )
        .unwrap();
        let result = module.load().unwrap().invoke("Main", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["11\tDivision by zero", "0", "5", "35"]
        );
    }

    #[test]
    fn supports_the_string_returning_versions_of_vba_slicing_and_trimming() {
        let module = parse_module(
            r#"
Sub Main()
    Debug.Print Left$("ABC", 2), VBA.Right$("ABC", 2), Mid$("ABC", 2)
    Debug.Print LTrim$(" A "), RTrim$(" A "), Trim$(" A ")
    Debug.Print IsNull(Left(Null, 1)), IsNull(Trim(Null))
    Debug.Print "L" & Space$(Number:=2) & "R", Len(Space(0))
    On Error Resume Next
    Debug.Print Left$(Null, 1)
    Debug.Print Err.Number
    Err.Clear
    Debug.Print Trim$(Null)
    Debug.Print Err.Number
    Err.Clear
    Debug.Print Space(-1)
    Debug.Print Err.Number
End Sub
"#,
        )
        .unwrap();
        let result = module.load().unwrap().invoke("Main", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "AB\tBC\tBC",
                "A \t A\tA",
                "True\tTrue",
                "L  R\t0",
                "94",
                "94",
                "5"
            ]
        );
    }

    #[test]
    fn binds_optional_indexes_before_a_class_property_setter_value() {
        let module = parse_module(
            r#"
Sub Main()
    Dim value As Probe
    Set value = New Probe
    value.Amount = 30
    Debug.Print value.Amount
End Sub
"#,
        )
        .unwrap();
        let class = parse_module(
            r#"
Private total As Long
Public Property Get Amount(Optional index As Long = 2) As Long
    Amount = total + index
End Property
Public Property Let Amount(Optional index As Long = 3, ByVal input As Long)
    total = input * index
End Property
"#,
        )
        .unwrap();
        let mut session = module.load_with_classes(&[("Probe", class)]).unwrap();
        assert_eq!(
            session.invoke("Main", &[]).unwrap().immediate_output,
            ["92"]
        );
    }

    #[test]
    fn resume_next_handles_errors_in_the_procedure_that_enabled_it() {
        let module = parse_module(
            r#"
Option Explicit
Sub Main()
    Dim result As Long
    result = 40
    On Error Resume Next
    If True Then
        result = 5 / 0
        Debug.Print Err.Number
        result = result + 1
    End If
    Err.Clear
    Debug.Print Err.Number
    Call Unhandled
    Debug.Print Err, result
    Call HandlesOwnError
    Debug.Print "returned"
End Sub
Sub Unhandled()
    Dim result As Long
    result = 5 / 0
    Debug.Print "unreachable"
End Sub
Sub HandlesOwnError()
    Dim result As Long
    On Error Resume Next
    result = 5 / 0
    Debug.Print Err.Number
End Sub
"#,
        )
        .unwrap();
        let result = module.load().unwrap().invoke("Main", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            ["11", "0", "11\t41", "11", "returned"]
        );
    }

    #[test]
    fn goto_zero_and_execution_limits_still_propagate_errors() {
        let module = parse_module(
            r#"
Sub Main()
    On Error Resume Next
    On Error GoTo 0
    Debug.Print 5 / 0
End Sub
Sub Limit()
    On Error Resume Next
    Do
    Loop
End Sub
"#,
        )
        .unwrap();
        let mut session = module.load().unwrap();
        assert_eq!(session.invoke("Main", &[]).unwrap_err().number, 11);
        assert_eq!(session.invoke("Limit", &[]).unwrap_err().number, 28);
    }

    #[test]
    fn with_retains_its_receiver_and_restores_it_after_nested_blocks() {
        let class = parse_module(
            "Public Number As Long\nPublic Child As Node\n\
             Private Sub Class_Terminate()\nDebug.Print Number\nEnd Sub\n",
        )
        .unwrap();
        let module = parse_module(
            r#"
Option Explicit
Sub Main()
    Dim root As Node
    Set root = New Node
    With root
        Dim local As Long
        Set root = Nothing
        .Number = 10
        Set .Child = New Node
        With .Child
            .Number = 20
            local = .Number
        End With
        Debug.Print .Number + local
    End With
    Debug.Print "finished"
End Sub
"#,
        )
        .unwrap();
        let result = module
            .load_with_classes(&[("Node", class)])
            .unwrap()
            .invoke("Main", &[])
            .unwrap();
        assert_eq!(result.immediate_output, ["30", "10", "20", "finished"]);
    }

    #[test]
    fn with_rejects_unqualified_members_outside_blocks_and_scalar_receivers() {
        let error = parse_module("Sub Main()\n.Value = 2\nEnd Sub\n").unwrap_err();
        assert_eq!(error.range.line, 2);

        let error = parse_module("Sub Main()\nWith 1\nEnd With\nEnd Sub\n")
            .unwrap()
            .load()
            .unwrap()
            .invoke("Main", &[])
            .unwrap_err();
        assert_eq!(error.number, 424);

        let error = parse_module(
            "Sub Main()\nDim item As Object\nWith item\n.Value = 2\nEnd With\nEnd Sub\n",
        )
        .unwrap()
        .load()
        .unwrap()
        .invoke("Main", &[])
        .unwrap_err();
        assert_eq!(error.number, 91);
    }

    #[test]
    fn dispatches_class_property_get_let_and_set_by_assignment_kind() {
        let class = parse_module(
            r#"
Option Explicit
Private stored As Long
Private peerItem As Boxed
Public Property Let Amount(ByVal index As Long, ByVal update As Long)
    stored = update + index
End Property
Public Property Get Amount(ByVal index As Long) As Long
    Amount = stored - index
    Exit Property
End Property
Public Property Set Peer(ByVal update As Boxed)
    Set peerItem = update
End Property
Public Property Get Peer() As Boxed
    Set Peer = peerItem
End Property
"#,
        )
        .unwrap();
        let module = parse_module(
            r#"
Sub Main()
    Dim left As Boxed, right As Boxed, alias As Boxed
    Set left = New Boxed
    Set right = New Boxed
    left.Amount(2) = 40
    Debug.Print left.Amount(1), right.Amount(0)
    Set left.Peer = right
    Set alias = left.Peer
    Debug.Print alias Is right
    Set left.Peer = Nothing
    Debug.Print left.Peer Is Nothing
End Sub
"#,
        )
        .unwrap();
        let report = module
            .load_with_classes(&[("Boxed", class)])
            .unwrap()
            .invoke("Main", &[])
            .unwrap();
        assert_eq!(report.immediate_output, ["41\t0", "True", "True"]);
        assert!(parse_module("Property Set Empty()\nEnd Property").is_err());
    }

    #[test]
    fn terminates_class_only_after_the_last_reference_is_released() {
        let class = parse_module(
            r#"
Private Sub Class_Initialize()
    Debug.Print "initialized"
End Sub
Private Sub Class_Terminate()
    Debug.Print "terminated"
End Sub
"#,
        )
        .unwrap();
        let module = parse_module(
            r#"
Sub Main()
    Dim one As Counter, two As Counter
    Set one = New Counter
    Set two = one
    Set one = Nothing
    Debug.Print "alias alive"
    Set two = Nothing
    Debug.Print "finished"
    Call Temporary
    Debug.Print "returned"
End Sub
Sub Temporary()
    Dim local As Counter
    Set local = New Counter
End Sub
"#,
        )
        .unwrap();
        let output = module
            .load_with_classes(&[("Counter", class)])
            .unwrap()
            .invoke("Main", &[])
            .unwrap()
            .immediate_output;
        assert_eq!(
            output,
            [
                "initialized",
                "alias alive",
                "terminated",
                "finished",
                "initialized",
                "terminated",
                "returned"
            ]
        );
    }

    #[test]
    fn creates_typed_classes_and_isolates_fields_and_statics_per_instance() {
        let class = parse_module(
            r#"
Option Explicit
Public Total As Long
Private Hidden As Long
Private Sub Class_Initialize()
    Me.Hidden = 5
    Total = 10
End Sub
Public Function Increment(ByRef operand As Long) As Long
    Static calls As Long
    calls = calls + 1
    operand = operand + 1
    Total = Total + Me.Hidden
    Increment = calls * 100 + Total
End Function
"#,
        )
        .unwrap();
        let module = parse_module(r#"
Option Explicit
Private retained As Counter
Sub First()
    Set retained = New Counter
End Sub
Sub Main()
    Dim another As Counter, alias As Counter, operand As Long
    Set another = New Counter
    Set alias = retained
    Debug.Print alias Is retained, another Is retained
    Debug.Print alias.Increment(operand), another.Increment(operand), alias.Increment(operand), operand
    another.Total = 27
    Debug.Print another.Total, alias.Total
End Sub
Sub Forbidden()
    Debug.Print retained.Hidden
End Sub
"#).unwrap();
        let mut session = module.load_with_classes(&[("Counter", class)]).unwrap();
        session.invoke("First", &[]).unwrap();
        assert_eq!(
            session.invoke("Main", &[]).unwrap().immediate_output,
            ["True\tFalse", "115\t115\t220\t3", "27\t20",]
        );
        assert_eq!(session.invoke("Forbidden", &[]).unwrap_err().number, 438);
    }

    #[test]
    fn sets_object_fields_and_rejects_mismatched_class_assignments() {
        let module = parse_module(
            r#"
Sub Main()
    Dim a As Node, b As Node
    Set a = New Node
    Set b = New Node
    Set a.NextNode = b
    Set b.NextNode = a
    Debug.Print a.NextNode Is b, b.NextNode Is a
    Set a.NextNode = Nothing
    Debug.Print a.NextNode Is Nothing
End Sub
Sub Invalid()
    Dim a As Node
    Set a = New Other
End Sub
"#,
        )
        .unwrap();
        let node = parse_module("Public NextNode As Node").unwrap();
        let other = parse_module("Public Name As String").unwrap();
        let mut session = module
            .load_with_classes(&[("Node", node), ("Other", other)])
            .unwrap();
        assert_eq!(
            session.invoke("Main", &[]).unwrap().immediate_output,
            ["True\tTrue", "True"]
        );
        assert_eq!(session.invoke("Invalid", &[]).unwrap_err().number, 13);
    }

    #[test]
    fn executes_typed_functions_and_module_state_with_byref_arguments() {
        let module = parse_module(
            r#"
Attribute VB_Name = "Probe"
Option Explicit
Private total As Long

Public Function RunProbe(ByVal amount As Long) As Long
    Dim n As Long
    n = amount
    Call AddOne(n)
    Call AddOne((n))
    total = total + n
    RunProbe = total
End Function

Private Sub AddOne(ByRef number As Long)
    number = number + 1
End Sub
"#,
        )
        .unwrap();
        let mut session = module.load().unwrap();
        assert_eq!(
            session.invoke("RUNPROBE", &[Value::Long(7)]).unwrap().value,
            Value::Long(8)
        );
        assert_eq!(
            session.invoke("RunProbe", &[Value::Long(4)]).unwrap().value,
            Value::Long(13)
        );
        assert_eq!(session.invoke("RunProbe", &[]).unwrap_err().number, 450);
    }

    #[test]
    fn static_locals_survive_calls_and_are_shared_by_recursive_frames() {
        let module = parse_module(
            r#"
Option Explicit

Function CountDown(ByVal n As Long) As Long
    Static counter As Long
    Dim transient As Long
    transient = transient + 1
    counter = counter + transient
    If n > 0 Then CountDown = CountDown(n - 1)
    CountDown = counter
End Function

Function Unrelated() As Long
    Static counter As Long
    counter = counter + 1
    Unrelated = counter
End Function
"#,
        )
        .unwrap();
        let mut first = module.load().unwrap();
        let mut second = module.load().unwrap();
        assert_eq!(
            first.invoke("CountDown", &[Value::Long(2)]).unwrap().value,
            Value::Long(3)
        );
        assert_eq!(
            first.invoke("CountDown", &[Value::Long(0)]).unwrap().value,
            Value::Long(4)
        );
        assert_eq!(
            first.invoke("Unrelated", &[]).unwrap().value,
            Value::Long(1)
        );
        assert_eq!(
            second.invoke("CountDown", &[Value::Long(0)]).unwrap().value,
            Value::Long(1)
        );
    }

    #[test]
    fn rejects_static_declaration_that_reuses_a_parameter_name() {
        let module =
            parse_module("Sub Example(ByVal count As Long)\nStatic count As Long\nEnd Sub")
                .unwrap();
        let error = module
            .load()
            .unwrap()
            .invoke("Example", &[Value::Long(1)])
            .unwrap_err();
        assert_eq!(error.range.unwrap().line, 2);
        assert_eq!(error.message, "Duplicate declaration count");
    }

    #[test]
    fn evaluates_loop_bounds_integer_arithmetic_and_branch_precedence() {
        let module = parse_module(
            r#"
Option Explicit
Sub Main()
    Dim i As Integer, sum As Long
    For i = 3 To 1 Step -1
        If i = 2 Then
            sum = sum + 10
        Else
            sum = sum + i
        End If
    Next i
    If Not sum = 14 Then Debug.Print "mismatch" Else Debug.Print sum, i
    Debug.Print 2 ^ 3 + 1, 5 \ 2, 5 Mod 2, CInt(2.5)
End Sub
"#,
        )
        .unwrap();
        assert_eq!(
            module
                .load()
                .unwrap()
                .invoke("Main", &[])
                .unwrap()
                .immediate_output,
            ["14\t0", "9\t2\t1\t2"]
        );
    }

    #[test]
    fn executes_pretest_posttest_and_nested_loop_exits() {
        let module = parse_module(
            r#"
Option Explicit
Sub Main()
    Dim count As Long, i As Long
    Do While Null
        count = 100
    Loop
    Do Until count = 2
        count = count + 1
    Loop
    Do
        count = count + 3
    Loop While False
    For i = 1 To 2
        Do
            If count = 5 Then Exit For
        Loop
    Next i
    Do
        For i = 1 To 2
            Exit Do
        Next i
        count = 100
    Loop
    Do
        Do
            Exit Do
        Loop
        count = count + 1
    Loop Until count = 6
    Debug.Print count, i
End Sub
"#,
        )
        .unwrap();
        assert_eq!(
            module
                .load()
                .unwrap()
                .invoke("Main", &[])
                .unwrap()
                .immediate_output,
            ["6\t1"]
        );
    }

    #[test]
    fn chooses_one_elseif_branch_and_runs_every_statement_of_the_inline_branch() {
        let module = parse_module(
            r#"
Sub Main()
    Dim result As Long
    If Null Then
        result = -1
    ElseIf 2 > 1 Then
        result = 4
    ElseIf 1 / 0 Then
        result = -2
    Else
        result = -3
    End If
    If result = 4 Then result = 5: result = result * 2 Else result = 6: result = 7
    If False Then result = 8: result = 9 Else result = result + 1: result = result * 2
    Debug.Print result
End Sub
"#,
        )
        .unwrap();
        assert_eq!(
            module
                .load()
                .unwrap()
                .invoke("Main", &[])
                .unwrap()
                .immediate_output,
            ["22"]
        );
    }

    #[test]
    fn while_wend_rechecks_condition_and_propagates_exit_to_enclosing_do() {
        let module = parse_module(
            r#"
Sub Main()
    Dim i As Long
    While Null
        i = 100
    Wend
    Do
        While i < 4
            i = i + 1
            If i = 2 Then Exit Do
        Wend
        i = 100
    Loop
    Debug.Print i
End Sub
"#,
        )
        .unwrap();
        assert_eq!(
            module
                .load()
                .unwrap()
                .invoke("Main", &[])
                .unwrap()
                .immediate_output,
            ["2"]
        );

        let invalid = "Sub Main()\nWhile True\nExit Do\nWend\nEnd Sub";
        assert!(parse_module(invalid).is_err());
    }

    #[test]
    fn rejects_misplaced_loop_exits_and_bounds_unconditional_loops() {
        let invalid = [
            "Sub Main()\nExit Do\nEnd Sub",
            "Sub Main()\nDo While True\nExit Do\nLoop Until False\nEnd Sub",
            "Sub Main()\nDo\nExit For\nLoop\nEnd Sub",
            "Function Main()\nExit Sub\nEnd Function",
        ];
        for source in invalid {
            assert!(parse_module(source).is_err(), "{source}");
        }

        let empty_loop = parse_module("Sub Main()\nDo\nLoop\nEnd Sub").unwrap();
        let error = empty_loop.load().unwrap().invoke("Main", &[]).unwrap_err();
        assert_eq!(error.range.unwrap().line, 2);
        assert_eq!(error.number, 28);
        assert_eq!(error.message, "Execution limit exceeded");
    }

    #[test]
    fn reads_and_writes_object_members_through_the_explicit_host() {
        use super::{Host, HostError, ObjectHandle};
        struct TestHost([Value; 2]);

        impl Host for TestHost {
            fn global(
                &mut self,
                name: &str,
                arguments: &[Value],
            ) -> Result<Option<Value>, HostError> {
                match (name, arguments) {
                    ("cell", [Value::Integer(index @ 1..=2)]) => {
                        Ok(Some(Value::Object(ObjectHandle((*index - 1) as u64))))
                    }
                    _ => Ok(None),
                }
            }
            fn member(
                &mut self,
                object: ObjectHandle,
                name: &str,
                arguments: &[Value],
            ) -> Result<Option<Value>, HostError> {
                if name == "value" && arguments.is_empty() {
                    Ok(self.0.get(object.0 as usize).cloned())
                } else {
                    Ok(None)
                }
            }
            fn default_member(
                &mut self,
                object: ObjectHandle,
                arguments: &[Value],
            ) -> Result<Option<Value>, HostError> {
                if arguments == [Value::Integer(1)] {
                    self.member(object, "value", &[])
                } else {
                    Ok(None)
                }
            }
            fn set_default_member(
                &mut self,
                object: ObjectHandle,
                arguments: &[Value],
                value: Value,
            ) -> Result<(), HostError> {
                if arguments == [Value::Integer(1)] {
                    self.set_member(object, "value", &[], value)
                } else {
                    Err(HostError::new(438, "Test object has no such index"))
                }
            }
            fn set_member(
                &mut self,
                object: ObjectHandle,
                name: &str,
                arguments: &[Value],
                value: Value,
            ) -> Result<(), HostError> {
                if name == "value"
                    && arguments.is_empty()
                    && let Some(slot) = self.0.get_mut(object.0 as usize)
                {
                    *slot = value;
                    Ok(())
                } else {
                    Err(HostError::new(438, "Test object has no such property"))
                }
            }
        }

        let module = parse_module(
            r#"
Sub Main()
    Dim stored As Object
    Cell(1).Value = 7
    Cell(2) = Cell(1) + 2
    Set stored = Cell(2)
    stored(1) = stored(1) + 1
    Debug.Print Cell(2)
End Sub
"#,
        )
        .unwrap();
        let mut host = TestHost([Value::Empty, Value::Empty]);
        let result = module
            .load()
            .unwrap()
            .invoke_with_host("Main", &[], &mut host)
            .unwrap();
        assert_eq!(result.immediate_output, ["10"]);
        assert_eq!(host.0, [Value::Integer(7), Value::Integer(10)]);
        assert_eq!(
            module
                .load()
                .unwrap()
                .invoke("Main", &[])
                .unwrap_err()
                .number,
            35
        );
    }

    #[test]
    fn inspects_variant_types_and_trims_vba_spaces() {
        let module = parse_module(
            r#"
Option Explicit
Sub Main()
    Dim data As Variant
    Debug.Print IsEmpty(data), IsNull(data), VarType(data)
    data = Null
    Debug.Print IsEmpty(data), IsNull(Trim(data)), VarType(data)
    Debug.Print VarType(12), VarType(CLng(12)), VarType(12#), VarType(True), VarType("")
    Debug.Print "[" & Trim("  語  ") & "]", "[" & LTrim("  x  ") & "]", "[" & RTrim("  x  ") & "]"
    Debug.Print VarType(vbNullString) = vbString, VarType(Null) = vbNull, "x" & vbTab & "y"
End Sub
Sub Invalid()
    Debug.Print Trim("first", "second")
End Sub
"#,
        )
        .unwrap();
        let mut session = module.load().unwrap();
        assert_eq!(
            session.invoke("Main", &[]).unwrap().immediate_output,
            [
                "True\tFalse\t0",
                "False\tTrue\t1",
                "2\t3\t5\t11\t8",
                "[語]\t[x  ]\t[  x]",
                "True\tTrue\tx\ty"
            ]
        );
        assert_eq!(session.invoke("Invalid", &[]).unwrap_err().number, 450);
    }

    #[test]
    fn reports_source_positions_and_bounds_recursion() {
        let module =
            parse_module("Option Explicit\nSub Main()\n    missing = 2\nEnd Sub\n").unwrap();
        let error = module.load().unwrap().invoke("Main", &[]).unwrap_err();
        assert_eq!(error.range.unwrap().line, 3);
        assert_eq!(error.number, 35);

        let module = parse_module("Sub Main()\n    Main\nEnd Sub\n").unwrap();
        assert_eq!(
            module
                .load()
                .unwrap()
                .invoke("Main", &[])
                .unwrap_err()
                .number,
            28
        );
    }
    #[test]
    fn resolves_qualified_vba_intrinsics_across_procedure_name_collisions() {
        let module = parse_module(
            r#"
Option Explicit
Function Trim(ByVal text As String) As String
    Trim = "local:" & text
End Function
Sub Main()
    Debug.Print Trim(" hi ")
    Debug.Print VBA.Trim(" hi ")
    Debug.Print vBa.CLng(2.5)
    Debug.Print VBA.IsNull(Null)
End Sub
"#,
        )
        .unwrap();
        let result = module.load().unwrap().invoke("Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["local: hi ", "hi", "2", "True"]);
    }
    #[test]
    fn jumps_to_named_and_numbered_labels_within_a_procedure() {
        let module = parse_module(
            r#"
Option Explicit
Sub Main()
    Dim n As Long
retry:
    n = n + 1
    If n < 3 Then GoTo RETRY
    For n = 1 To 10
        GoTo 0100
    Next
    Debug.Print "skipped"
100 Debug.Print n
    GoTo finished
    Debug.Print "skipped again"
finished: Debug.Print "done"
End Sub
"#,
        )
        .unwrap();
        let result = module.load().unwrap().invoke("Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["1", "done"]);
    }

    #[test]
    fn diagnoses_duplicate_missing_and_inaccessible_jump_labels() {
        for (code, expected) in [
            (
                "start:
START:",
                "Duplicate VBA label",
            ),
            ("GoTo undefined", "VBA jump target"),
            (
                "GoTo inside
For n = 1 To 2
inside:
Next",
                "VBA jump target",
            ),
        ] {
            let error = parse_module(&format!(
                "Sub Main()
{code}
End Sub"
            ))
            .err()
            .unwrap();
            assert!(error.message.contains(expected), "{error:?}");
        }
    }
    #[test]
    fn label_error_handlers_propagate_errors_to_inactive_callers_and_resume_at_labels() {
        let module = parse_module(
            r#"
Sub Main()
    On Error GoTo outer
    Call Inner
    Debug.Print "skipped"
again:
    Debug.Print Err.Number
    Call Inner
    Exit Sub
outer:
    Static calls As Long
    calls = calls + 1
    Debug.Print Err.Number
    If calls = 1 Then Resume again
End Sub

Sub Inner()
    On Error GoTo 100
    If True Then
        Debug.Print 1 / 0
    End If
    Exit Sub
100 Debug.Print Err.Number
    Debug.Print CInt(999999)
End Sub
"#,
        )
        .unwrap();
        let result = module.load().unwrap().invoke("Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["11", "6", "0", "11", "6"]);
    }

    #[test]
    fn reports_resume_without_an_active_error_and_missing_handler_labels() {
        let module = parse_module(
            "Sub Main()
Resume Done
Done:
End Sub",
        )
        .unwrap();
        assert_eq!(
            module
                .load()
                .unwrap()
                .invoke("Main", &[])
                .unwrap_err()
                .number,
            20
        );
        let invalid = parse_module(
            "Sub Main()
On Error GoTo Missing
End Sub",
        );
        assert!(invalid.err().unwrap().message.contains("top-level label"));
    }
    #[test]
    fn returns_from_nested_gosub_in_reverse_order() {
        let module = parse_module(
            r#"
Sub Main()
    GoSub first
    Debug.Print "main"
    Exit Sub
first:
    GoSub 200
    Debug.Print "first"
    If True Then Return
200 Debug.Print "second"
    Return
End Sub
"#,
        )
        .unwrap();
        let result = module.load().unwrap().invoke("Main", &[]).unwrap();
        assert_eq!(result.immediate_output, ["second", "first", "main"]);
    }

    #[test]
    fn reports_unmatched_return_and_bounds_recursive_gosub() {
        let module = parse_module(
            r#"
Sub Unmatched()
    On Error Resume Next
    Return
    Debug.Print Err.Number
End Sub
Sub Bounded()
recurse:
    GoSub recurse
End Sub
"#,
        )
        .unwrap();
        let mut session = module.load().unwrap();
        assert_eq!(
            session.invoke("Unmatched", &[]).unwrap().immediate_output,
            ["3"]
        );
        assert_eq!(session.invoke("Bounded", &[]).unwrap_err().number, 28);
    }
    #[test]
    fn checks_the_library_name_for_qualified_host_types() {
        let valid = parse_module(
            "Sub Probe()
Dim r As Excel.Range
Dim c As MSForms.Controls
End Sub",
        )
        .unwrap();
        assert!(valid.load().is_ok());
        let wrong_library = parse_module(
            "Sub Probe()
Dim r As MSForms.Range
End Sub",
        )
        .unwrap();
        let error = wrong_library.load().err().unwrap();
        assert_eq!(error.number, 35);
        assert!(error.message.contains("msforms.range"));
    }
    #[test]
    fn tracing_records_nested_calls_and_errors_without_changing_results() {
        use super::TraceKind;
        let module = parse_module(
            r#"
Attribute VB_Name = "Probe"
Sub Main()
    On Error Resume Next
    Call Fail
    Debug.Print Err.Number
End Sub
Sub Fail()
    Debug.Print 1 / 0
End Sub
"#,
        )
        .unwrap();
        let mut session = module.load().unwrap();
        session.set_tracing(true);
        assert_eq!(
            session.invoke("Main", &[]).unwrap().immediate_output,
            ["11"]
        );
        let trace = session.execution_trace().unwrap();
        assert_eq!(trace.events[0].kind, TraceKind::Call);
        assert_eq!(trace.events[0].module.as_deref(), Some("Probe"));
        assert!(
            trace
                .events
                .iter()
                .any(|event| event.depth == 1 && event.kind == TraceKind::Error(11))
        );
        assert_eq!(trace.events.last().unwrap().kind, TraceKind::Return);
        session.set_tracing(false);
        session.invoke("Main", &[]).unwrap();
        assert!(session.execution_trace().is_none());
    }

    #[test]
    fn tracing_keeps_a_bounded_prefix_when_execution_fails() {
        let module = parse_module(
            "Sub Probe()
Dim i As Long
For i = 1 To 2000
 i = i
Next
Debug.Print 1 / 0
End Sub",
        )
        .unwrap();
        let mut session = module.load().unwrap();
        session.set_tracing(true);
        let error = session.invoke("Probe", &[]).unwrap_err();
        assert_eq!(error.number, 11);
        let trace = session.execution_trace().unwrap();
        assert_eq!(trace.events.len(), 1024);
        assert!(trace.truncated);
    }
}
