// SPDX-License-Identifier: AGPL-3.0-only

use ibis_vba::{HostError, Value};
use windows::{
    Win32::System::Com::{DISPATCH_FLAGS, DISPATCH_METHOD, DISPATCH_PROPERTYGET},
    core::GUID,
};

pub(super) const DOCUMENT: GUID = GUID::from_u128(0x88d96a05_f192_11d4_a65f_0040963251e5);

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum Kind {
    Document,
    Element,
    Node,
    NodeList,
    Attributes,
    ParseError,
}

// A generic Node dispatch can come from XPath or a collection. Bind its
// actual DOM subtype without granting permission to create another class.
pub(super) fn node_supports(code: i32, class: &str) -> bool {
    let interface = match code {
        1 => "IXMLDOMElement",
        2 => "IXMLDOMAttribute",
        3 => "IXMLDOMText",
        4 => "IXMLDOMCDATASection",
        5 => "IXMLDOMEntityReference",
        6 => "IXMLDOMEntity",
        7 => "IXMLDOMProcessingInstruction",
        8 => "IXMLDOMComment",
        9 => "IXMLDOMDocument",
        10 => "IXMLDOMDocumentType",
        11 => "IXMLDOMDocumentFragment",
        12 => "IXMLDOMNotation",
        _ => return false,
    };
    interface.eq_ignore_ascii_case(class)
        || code == 4 && class.eq_ignore_ascii_case("IXMLDOMText")
        || matches!(code, 3 | 4 | 8) && class.eq_ignore_ascii_case("IXMLDOMCharacterData")
}

impl Kind {
    pub(super) fn name(self) -> &'static str {
        match self {
            Self::Document => "DOMDocument60",
            Self::Element => "IXMLDOMElement",
            Self::Node => "IXMLDOMNode",
            Self::NodeList => "IXMLDOMNodeList",
            Self::Attributes => "IXMLDOMNamedNodeMap",
            Self::ParseError => "IXMLDOMParseError",
        }
    }

    pub(super) fn flags(self, member: &str) -> Option<DISPATCH_FLAGS> {
        let (methods, properties): (&[&str], &[&str]) = match self {
            Self::Document => (
                &[
                    "loadxml",
                    "selectnodes",
                    "selectsinglenode",
                    "getelementsbytagname",
                    "createelement",
                    "createtextnode",
                    "createcomment",
                    "createcdatasection",
                    "createdocumentfragment",
                    "createprocessinginstruction",
                    "insertbefore",
                    "replacechild",
                    "clonenode",
                    "haschildnodes",
                    "createattribute",
                    "appendchild",
                    "removechild",
                    "setproperty",
                    "getproperty",
                ],
                &[
                    "documentelement",
                    "nodetype",
                    "nodetypestring",
                    "nodename",
                    "nodevalue",
                    "parseerror",
                    "xml",
                    "text",
                    "childnodes",
                    "firstchild",
                    "lastchild",
                    "async",
                    "validateonparse",
                    "resolveexternals",
                    "preservewhitespace",
                ],
            ),
            Self::Element | Self::Node => (
                &[
                    "selectnodes",
                    "selectsinglenode",
                    "getelementsbytagname",
                    "appendchild",
                    "removechild",
                    "insertbefore",
                    "replacechild",
                    "haschildnodes",
                    "clonenode",
                    "getattribute",
                    "substringdata",
                    "appenddata",
                    "insertdata",
                    "deletedata",
                    "replacedata",
                    "splittext",
                    "getattributenode",
                    "setattributenode",
                    "removeattributenode",
                    "setattribute",
                    "removeattribute",
                ],
                &[
                    "xml",
                    "text",
                    "nodename",
                    "nodevalue",
                    "nodetype",
                    "nodetypestring",
                    "tagname",
                    "name",
                    "value",
                    "data",
                    "target",
                    "length",
                    "specified",
                    "namespaceuri",
                    "prefix",
                    "basename",
                    "attributes",
                    "childnodes",
                    "firstchild",
                    "lastchild",
                    "parentnode",
                    "nextsibling",
                    "previoussibling",
                    "ownerdocument",
                ],
            ),
            Self::NodeList => (&["nextnode", "reset"], &["length", "item"]),
            Self::Attributes => (
                &["getnameditem", "setnameditem", "getqualifieditem", "removenameditem", "removequalifieditem", "nextnode", "reset"],
                &["length", "item"],
            ),
            Self::ParseError => (
                &[],
                &[
                    "errorcode",
                    "reason",
                    "url",
                    "line",
                    "linepos",
                    "filepos",
                    "srctext",
                ],
            ),
        };
        if methods.contains(&member) {
            Some(DISPATCH_METHOD)
        } else if properties.contains(&member) {
            Some(DISPATCH_PROPERTYGET)
        } else {
            None
        }
    }

    pub(super) fn child(self, member: &str) -> Option<Self> {
        Some(match (self, member) {
            (Self::Document, "documentelement" | "createelement") => Self::Element,
            (Self::Document, "parseerror") => Self::ParseError,
            (_, "attributes") => Self::Attributes,
            (_, "childnodes" | "selectnodes" | "getelementsbytagname") => Self::NodeList,
            (_, "ownerdocument") => Self::Document,
            (
                _,
                "firstchild" | "lastchild" | "parentnode" | "nextsibling" | "previoussibling"
                | "selectsinglenode" | "createtextnode" | "createattribute" | "appendchild"
                | "createcomment" | "createcdatasection" | "createdocumentfragment" | "createprocessinginstruction"
                | "removechild" | "insertbefore" | "replacechild" | "clonenode" | "getnameditem"
                | "setattributenode" | "removeattributenode" | "setnameditem"
                | "getattributenode" | "getqualifieditem" | "removenameditem" | "removequalifieditem"
                | "splittext" | "nextnode",
            )
            | (Self::NodeList | Self::Attributes, "item" | "_newenum") => Self::Node,
            _ => return None,
        })
    }

    pub(super) fn validate_call(self, member: &str, arguments: &[Value]) -> Result<(), HostError> {
        if self != Self::Document {
            return Ok(());
        }
        if member == "loadxml" {
            const MAX_XML_UNITS: usize = 4 * 1024 * 1024;
            let [Value::Text(xml)] = arguments else {
                return Err(HostError::new(13, "LoadXML expects one XML string"));
            };
            if xml.encode_utf16().take(MAX_XML_UNITS + 1).count() > MAX_XML_UNITS {
                return Err(HostError::new(
                    14,
                    "XML input exceeds the VBA document size limit",
                ));
            }
        }
        if member == "setproperty"
            && !matches!(arguments, [Value::Text(property), Value::Text(value)]
                if property.eq_ignore_ascii_case("SelectionNamespaces")
                    || (property.eq_ignore_ascii_case("SelectionLanguage") && value.eq_ignore_ascii_case("XPath")))
        {
            return Err(HostError::new(
                70,
                "This XML parser option cannot be changed",
            ));
        }
        Ok(())
    }

    pub(super) fn validate_write(self, member: &str, value: &Value) -> Result<(), HostError> {
        match (self, member) {
            (Self::Document, "async" | "validateonparse" | "resolveexternals")
                if matches!(
                    value,
                    Value::Boolean(false) | Value::Integer(0) | Value::Long(0)
                ) =>
            {
                Ok(())
            }
            (Self::Document, "async" | "validateonparse" | "resolveexternals") => Err(
                HostError::new(70, "This XML parser option cannot be enabled"),
            ),
            (Self::Document, "preservewhitespace")
            | (Self::Node, "value" | "data")
            | (Self::Element | Self::Node, "text" | "nodevalue") => Ok(()),
            _ => Err(HostError::new(438, "The XML property cannot be assigned")),
        }
    }
}

#[cfg(test)]
mod tests {
    use ibis_doc_model::Document;
    use ibis_formats::{Kind, blank};

    #[test]
    fn vba_msxml_dom_parses_edits_and_enumerates_without_external_resolution() {
        let mut document = Document::new(blank(Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let output = crate::vba_host::run_workbook_macro(
            &mut document,
            sheet,
            r#"
Sub Main()
    Dim xml As Object, node As Object, nodes As Object
    Set xml = CreateObject("MSXML2.DOMDocument.6.0")
    xml.Async = False
    Debug.Print xml.LoadXML("<rows><entry code='A'>one</entry><entry code='B'>two</entry></rows>")
    Debug.Print xml.nodeType, xml.HasChildNodes, xml.DocumentElement.nodeType
    Debug.Print xml.createComment("note").nodeType, xml.createCDATASection("a<b").nodeType, xml.createDocumentFragment().nodeType
    Dim instruction As Object
    Set instruction = xml.createProcessingInstruction("probe", "alpha")
    Debug.Print instruction.nodeType, instruction.target, instruction.data
    instruction.data = "beta"
    xml.insertBefore instruction, xml.documentElement
    Debug.Print xml.firstChild.nodeName, xml.firstChild.nodeValue
    xml.removeChild instruction
    Set nodes = xml.SelectNodes("/rows/entry")
    Debug.Print nodes.Length, nodes(0).GetAttribute("code")
    For Each node In nodes
        Debug.Print node.Text
    Next
    Set node = xml.SelectSingleNode("/rows/entry[@code='B']")
    node.Text = "updated"
    node.SetAttribute "code", "C"
    Debug.Print xml.SelectSingleNode("/rows/entry[@code='C']").Text
    Debug.Print xml.SelectSingleNode("/missing") Is Nothing
    Debug.Print xml.LoadXML("<r xmlns:q='urn:test' q:key='9' code='B'/>")
    Set node = xml.documentElement
    Debug.Print node.getAttributeNode("code").nodeValue
    Debug.Print node.Attributes.getQualifiedItem("key", "urn:test").nodeValue
    Debug.Print node.Attributes.removeQualifiedItem("key", "urn:test").nodeName
    Debug.Print node.Attributes.removeNamedItem("code").nodeValue
    Debug.Print node.getAttributeNode("code") Is Nothing
    Dim attr As Object, replacement As Object, oldAttr As Object
    Set attr = xml.createAttribute("code")
    attr.nodeValue = "first"
    node.setAttributeNode attr
    Set replacement = xml.createAttribute("code")
    replacement.nodeValue = "second"
    Dim inserted As Object
    Set inserted = node.attributes.setNamedItem(replacement)
    Debug.Print attr.nodeValue, node.getAttribute("code")
    Debug.Print inserted.nodeValue, inserted Is replacement
    Set oldAttr = node.setAttributeNode(attr)
    Debug.Print oldAttr.nodeValue, node.getAttribute("code")
    Debug.Print node.removeAttributeNode(attr).nodeValue
    Debug.Print node.getAttributeNode("code") Is Nothing
    On Error Resume Next
    xml.ResolveExternals = True
    Debug.Print Err.Number
    Err.Clear
    xml.SetProperty "ProhibitDTD", False
    Debug.Print Err.Number
    On Error GoTo 0
    Debug.Print xml.LoadXML("<unclosed>"), xml.ParseError.ErrorCode <> 0
End Sub
"#,
            "Main",
            &[],
        )
        .unwrap();
        assert_eq!(
            output.immediate_output,
            [
                "True",
                "9\tTrue\t1",
                "8\t4\t11",
                "7\tprobe\talpha",
                "probe\tbeta",
                "2\tA",
                "one",
                "two",
                "updated",
                "True",
                "True",
                "B",
                "9",
                "q:key",
                "B",
                "True",
                "first\tsecond",
                "second\tTrue",
                "second\tfirst",
                "first",
                "True",
                "70",
                "70",
                "False\tTrue"
            ],
        );
    }
}
