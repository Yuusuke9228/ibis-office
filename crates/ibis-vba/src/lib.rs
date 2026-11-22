// SPDX-License-Identifier: AGPL-3.0-only

//! VBA language services for ibisOffice.

mod execute;
mod host;
mod source;
mod syntax;
mod value;

pub use source::{SourceError, SourceRange, Token, TokenKind, tokenize};

pub use syntax::{Module, parse_module};

pub use execute::{Evaluation, RuntimeError, Session};
pub use host::{Host, HostError, ObjectHandle};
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
    Cell(1).Value = 7
    Cell(2) = Cell(1) + 2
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
        assert_eq!(result.immediate_output, ["9"]);
        assert_eq!(host.0, [Value::Integer(7), Value::Integer(9)]);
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
