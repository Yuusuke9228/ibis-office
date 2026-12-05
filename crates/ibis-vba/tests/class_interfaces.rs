// SPDX-License-Identifier: AGPL-3.0-only

use ibis_vba::parse_module;

#[test]
fn implements_exposes_private_implementations_through_the_correct_interface_view() {
    let contract = parse_module(
        r#"
Public Function Increase(ByRef count As Long, ByVal units As Long) As Long
End Function
Public Property Get Text() As String
Attribute Text.VB_UserMemId = 0
End Property
Public Property Let Text(ByVal value As String)
End Property
"#,
    )
    .unwrap();
    let class = parse_module(
        r#"
Implements ICounter
Private label As String

Private Function ICounter_Increase(ByRef counter As Long, ByVal stepSize As Long) As Long
    counter = counter + stepSize
    ICounter_Increase = counter
End Function
Private Property Get ICounter_Text() As String
    ICounter_Text = label
End Property
Private Property Let ICounter_Text(ByVal value As String)
    label = value
End Property
Public Function Increase(ByRef count As Long, ByVal units As Long) As Long
    Increase = -1
End Function
"#,
    )
    .unwrap();
    let main = parse_module(
        r#"
Sub Run()
    Dim real As Counter
    Dim via As ICounter
    Dim count As Long
    Set real = New Counter
    Set via = real
    Debug.Print TypeOf real Is ICounter, real Is via
    Debug.Print via.Increase(units:=3, count:=count), count
    Debug.Print real.Increase(count, 3), count
    via.Text = "implementation"
    Debug.Print via.Text, CStr(via)
    Debug.Print CallByName(via, "Text", vbGet)
    Set real = via
    Debug.Print TypeOf via Is Counter
End Sub
"#,
    )
    .unwrap();
    let result = main
        .load_with_classes(&[("ICounter", contract), ("Counter", class)])
        .unwrap()
        .invoke("Run", &[])
        .unwrap();
    assert_eq!(
        result.immediate_output,
        [
            "True\tTrue",
            "3\t3",
            "-1\t3",
            "implementation\timplementation",
            "implementation",
            "True"
        ]
    );
}

#[test]
fn a_linked_class_requires_all_interface_members_and_matching_parameter_mechanisms() {
    let main = parse_module("Sub Main()\nEnd Sub").unwrap();
    let interface = parse_module("Public Sub Assign(ByRef value As Long)\nEnd Sub").unwrap();
    for source in [
        "Implements ITarget",
        "Implements ITarget\nPrivate Sub ITarget_Assign(ByVal value As Long)\nEnd Sub",
    ] {
        let class = parse_module(source).unwrap();
        let error = main
            .load_with_classes(&[("ITarget", interface.clone()), ("Target", class)])
            .err()
            .expect("invalid implementation rejected while linking");
        assert!(error.message.contains("itarget.assign"));
    }
}
