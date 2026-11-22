// SPDX-License-Identifier: AGPL-3.0-only

//! VBA language services for ibisOffice.

mod execute;
mod source;
mod syntax;
mod value;

pub use source::{SourceError, SourceRange, Token, TokenKind, tokenize};

pub use syntax::{Module, parse_module};

pub use execute::{Evaluation, RuntimeError, Session};
pub use value::Value;

#[cfg(test)]
mod tests {
    use super::{Value, parse_module};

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
}
