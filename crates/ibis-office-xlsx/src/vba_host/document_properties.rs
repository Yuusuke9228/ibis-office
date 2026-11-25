// SPDX-License-Identifier: AGPL-3.0-only

use ibis_doc_model::{CustomProperty, CustomPropertyValue};
use ibis_vba::{HostError, ObjectHandle, Value};

use super::{APPLICATION_OBJECT, MAX_RANGE_OBJECTS, WORKBOOK_OBJECT, WorksheetHost, excel_index};

pub(super) const COLLECTION: ObjectHandle = ObjectHandle((1 << 40) - 1);
const ENTRY_BASE: u64 = 1 << 40;

pub(super) fn property_index(object: ObjectHandle) -> Option<usize> {
    let index = object.0.checked_sub(ENTRY_BASE)?;
    (index < MAX_RANGE_OBJECTS as u64).then_some(index as usize)
}

fn object(index: usize) -> Value {
    Value::Object(ObjectHandle(ENTRY_BASE + index as u64))
}

impl WorksheetHost<'_> {
    fn custom_properties(&self) -> Result<&[CustomProperty], HostError> {
        self.staged
            .presentation()
            .workbook
            .as_ref()
            .map(|book| book.properties.custom.as_slice())
            .ok_or_else(|| HostError::new(91, "The workbook is not available"))
    }

    pub(super) fn custom_document_properties(
        &self,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        if arguments.is_empty() {
            Ok(Some(Value::Object(COLLECTION)))
        } else {
            self.custom_properties_member("item", arguments)
        }
    }

    pub(super) fn custom_properties_member(
        &self,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let properties = self.custom_properties()?;
        match (name, arguments) {
            ("count", []) => Ok(Some(Value::Long(properties.len() as i32))),
            ("application", []) => Ok(Some(Value::Object(APPLICATION_OBJECT))),
            ("parent", []) => Ok(Some(Value::Object(WORKBOOK_OBJECT))),
            ("item", [] | [Value::Missing]) => Err(HostError::new(
                449,
                "DocumentProperties.Item requires Index",
            )),
            ("item", [index]) => {
                let index = match index {
                    Value::Text(name) => properties
                        .iter()
                        .position(|property| property.name.eq_ignore_ascii_case(name)),
                    _ => Some(excel_index(index, i32::MAX as u32)? as usize),
                }
                .filter(|&index| index < properties.len())
                .ok_or_else(|| HostError::new(9, "Custom document property was not found"))?;
                if index >= MAX_RANGE_OBJECTS {
                    return Err(HostError::new(28, "Too many custom document properties"));
                }
                Ok(Some(object(index)))
            }
            ("item", _) => Err(HostError::new(
                450,
                "DocumentProperties.Item takes one index",
            )),
            _ => Ok(None),
        }
    }

    pub(super) fn enumerate_document_properties(&self) -> Result<Option<Vec<Value>>, HostError> {
        let count = self.custom_properties()?.len();
        if count > MAX_RANGE_OBJECTS {
            return Err(HostError::new(28, "Too many custom document properties"));
        }
        Ok(Some((0..count).map(object).collect()))
    }

    pub(super) fn document_property_member(
        &self,
        index: usize,
        name: &str,
        arguments: &[Value],
    ) -> Result<Option<Value>, HostError> {
        let property = self
            .custom_properties()?
            .get(index)
            .ok_or_else(|| HostError::new(91, "The custom document property is not available"))?;
        let value = match (name, arguments) {
            ("name", []) => Value::Text(property.name.clone()),
            ("type", []) => Value::Long(match property.value {
                CustomPropertyValue::Integer(_) => 1,
                CustomPropertyValue::Bool(_) => 2,
                CustomPropertyValue::DateTime(_) => 3,
                CustomPropertyValue::Text(_) => 4,
                CustomPropertyValue::Number(_) => 5,
            }),
            ("value", []) => match &property.value {
                CustomPropertyValue::Integer(value) => Value::Long(*value),
                CustomPropertyValue::Bool(value) => Value::Boolean(*value),
                CustomPropertyValue::Text(value) => Value::Text(value.clone()),
                CustomPropertyValue::Number(value) => Value::Double(
                    value
                        .parse::<f64>()
                        .ok()
                        .filter(|value| value.is_finite())
                        .ok_or_else(|| HostError::new(13, "Invalid numeric document property"))?,
                ),
                CustomPropertyValue::DateTime(value) => Value::from_iso_document_date(value)
                    .ok_or_else(|| HostError::new(13, "Invalid date document property"))?,
            },
            _ => return Ok(None),
        };
        Ok(Some(value))
    }
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::{Command, CustomProperty, CustomPropertyValue, Document, SheetCommand};
    use ibis_formats::{Kind, blank_file, open};

    use crate::vba_host::run_workbook_macro;

    #[test]
    fn vba_reads_typed_custom_document_properties_from_saved_ooxml() {
        let original = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(original.presentation);
        let mut properties = document
            .presentation()
            .workbook
            .as_ref()
            .unwrap()
            .properties
            .clone();
        properties.custom = [
            ("Status", CustomPropertyValue::Text("  許可  ".into())),
            ("Approved", CustomPropertyValue::Bool(true)),
            ("Count", CustomPropertyValue::Integer(3)),
            ("Amount", CustomPropertyValue::Number("3".into())),
            (
                "Signed",
                CustomPropertyValue::DateTime("1899-12-29T12:00:00Z".into()),
            ),
        ]
        .into_iter()
        .map(|(name, value)| CustomProperty {
            name: name.into(),
            value,
        })
        .collect();
        document
            .execute(vec![Command::Sheet(SheetCommand::SetDocumentProperties(
                properties,
            ))])
            .unwrap();
        let saved = original
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let mut document = Document::new(open(saved).unwrap().presentation);
        let sheet = document.presentation().slides[0].id;
        let source = r#"
Sub InspectProperties()
    Dim p As Office.DocumentProperty
    Dim props As Office.DocumentProperties
    Set props = ThisWorkbook.CustomDocumentProperties
    Debug.Print props.Count, TypeName(props.Parent), TypeName(props.Application)
    Debug.Print props.Item(Index:="status").Value, props(2).Value, ThisWorkbook.CustomDocumentProperties("Count").Value
    For Each p In props
        Debug.Print p.Name, p.Type, VarType(p.Value)
    Next
    Debug.Print CDbl(props.Item("Signed").Value)
    On Error Resume Next
    Debug.Print props.Item("Missing").Value
    Debug.Print Err.Number
End Sub
"#;
        let result =
            run_workbook_macro(&mut document, sheet, source, "InspectProperties", &[]).unwrap();
        assert_eq!(
            result.immediate_output,
            [
                "5\tWorkbook\tApplication",
                "  許可  \tTrue\t3",
                "Status\t4\t8",
                "Approved\t2\t11",
                "Count\t1\t3",
                "Amount\t5\t5",
                "Signed\t3\t7",
                "-1.5",
                "9",
            ]
        );
        assert_eq!(document.undo_len(), 0);
    }
    #[test]
    fn vba_workbook_metadata_save_preserves_linked_properties_and_native_ids() {
        let original = open(blank_file(Kind::Workbook).unwrap()).unwrap();
        let mut document = Document::new(original.presentation);
        let mut props = ibis_doc_model::DocProperties::default();
        let property = |name: &str, value| CustomProperty {
            name: name.into(),
            value,
        };
        props
            .custom
            .push(property("Seed", CustomPropertyValue::Integer(1)));
        document
            .execute(vec![Command::Sheet(SheetCommand::SetDocumentProperties(
                props,
            ))])
            .unwrap();
        let saved = original
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let mut package = ibis_ooxml::Package::open(saved).unwrap();
        let name = "docProps/custom.xml";
        let raw = br#"<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes" xmlns:x="urn:external-properties">
<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="93" name="Linked" linkTarget="DataRef" x:vendor="retained"><vt:lpstr> untouched </vt:lpstr></property>
<x:metadata code="verbatim" />
<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="18" name="Edit"><vt:i4>7</vt:i4></property>
<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="52" name="Drop"><vt:bool>true</vt:bool></property>
</Properties>"#;
        package.set_bytes(name, raw.to_vec());
        let workbook = open(package.save(Default::default()).unwrap()).unwrap();
        let mut document = Document::new(workbook.presentation);
        let mut props = document
            .presentation()
            .workbook
            .as_ref()
            .unwrap()
            .properties
            .clone();
        let linked = props.custom[0].clone();
        let mut invalid = props.clone();
        invalid.custom[0].value = CustomPropertyValue::Text("would overwrite linked data".into());
        document
            .execute(vec![Command::Sheet(SheetCommand::SetDocumentProperties(
                invalid,
            ))])
            .unwrap();
        assert!(
            workbook
                .source
                .save(document.presentation(), Default::default())
                .is_err()
        );
        assert!(document.undo());
        props.custom = vec![
            property("New", CustomPropertyValue::Bool(false)),
            linked,
            property("Edit", CustomPropertyValue::Integer(9)),
        ];
        document
            .execute(vec![Command::Sheet(SheetCommand::SetDocumentProperties(
                props.clone(),
            ))])
            .unwrap();
        let saved = workbook
            .source
            .save(document.presentation(), Default::default())
            .unwrap();
        let package = ibis_ooxml::Package::open(saved.clone()).unwrap();
        let xml = String::from_utf8(package.read(name).unwrap()).unwrap();
        assert!(xml.contains(r#"pid="93" name="Linked" linkTarget="DataRef" x:vendor="retained"><vt:lpstr> untouched </vt:lpstr>"#));
        assert!(xml.contains(r#"<x:metadata code="verbatim" />"#));
        assert!(xml.contains(r#"pid="18" name="Edit""#));
        assert!(
            xml.contains(r#"pid="94" fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" name="New""#)
        );
        assert!(!xml.contains(r#"name="Drop""#));
        let reopened = open(saved).unwrap();
        assert_eq!(
            reopened.presentation.workbook.as_ref().unwrap().properties,
            props
        );
    }
}
