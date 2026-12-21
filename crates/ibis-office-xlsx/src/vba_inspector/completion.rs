// SPDX-License-Identifier: AGPL-3.0-only

use std::{
    cell::RefCell,
    collections::{BTreeMap, BTreeSet},
    ops::Range,
    rc::{Rc, Weak},
};

use gpui_kit::component::input::{CompletionProvider, DefinitionProvider, EditorState, HoverProvider, RopeExt};
use gpui_kit::{App, AppContext as _, Context, Task, Window};
use ibis_vba::{Token, TokenKind, tokenize};
use lsp_types::{
    CompletionContext, CompletionItem, CompletionItemKind, CompletionResponse, CompletionTextEdit,
    TextEdit,
};

use super::references::{CatalogReturn, CatalogType};
use super::{Module, ModuleKind};
use crate::vba_host::ControlKind;

const FIXED_FORMAT_SIGNATURE: &str = "(Type, [FileName], [Quality], [IncludeDocProperties], [IgnorePrintAreas], [From], [To], [OpenAfterPublish], [FixedFormatExtClassPtr])";

const FINANCIAL_FUNCTIONS: &[(&str, &str)] = &[
    ("FV", "(Rate, NPer, Pmt, [PV], [Due]) As Double"),
    ("PV", "(Rate, NPer, Pmt, [FV], [Due]) As Double"),
    ("Pmt", "(Rate, NPer, PV, [FV], [Due]) As Double"),
    ("NPer", "(Rate, Pmt, PV, [FV], [Due]) As Double"),
    ("SLN", "(Cost, Salvage, Life) As Double"),
    ("SYD", "(Cost, Salvage, Life, Period) As Double"),
    ("NPV", "(Rate, Values As Double()) As Double"),
    (
        "MIRR",
        "(Values As Double(), FinanceRate, ReinvestRate) As Double",
    ),
    ("IPmt", "(Rate, Per, NPer, PV, [FV], [Due]) As Double"),
    ("PPmt", "(Rate, Per, NPer, PV, [FV], [Due]) As Double"),
    ("DDB", "(Cost, Salvage, Life, Period, [Factor]) As Double"),
    ("IRR", "(Values As Double(), [Guess]) As Double"),
    ("Rate", "(NPer, Pmt, PV, [FV], [Due], [Guess]) As Double"),
];

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Kind {
    Application,
    WorksheetFunction,
    Workbook,
    Workbooks,
    AddIns,
    AddIn,
    Sheets,
    Window,
    Windows,
    Worksheets,
    Worksheet,
    PageSetup,
    Outline,
    Graphic,
    WorksheetProtection,
    AllowEditRanges,
    AllowEditRange,
    WorksheetTab,
    AutoFilter,
    Filters,
    Filter,
    Sort,
    SortFields,
    SortField,
    SortOnValue,
    ChartObjects,
    ChartObject,
    Chart,
    ChartTitle,
    DataTable,
    Legend,
    SeriesCollection,
    ChartGroups,
    ChartGroup,
    Series,
    DataLabels,
    DataLabel,
    Axes,
    Axis,
    AxisTitle,
    Gridlines,
    TickLabels,
    ChartArea,
    ChartFormat,
    Point,
    Points,
    PlotArea,
    Names,
    Name,
    Range,
    DisplayFormat,
    FormatConditions,
    FormatCondition,
    Top10,
    AboveAverage,
    UniqueValues,
    Databar,
    ConditionValue,
    ColorScale,
    ColorScaleCriteria,
    ColorScaleCriterion,
    IconSetCondition,
    IconSets,
    IconSet,
    IconCriteria,
    IconCriterion,
    Icon,
    FormatColor,
    Areas,
    Font,
    Interior,
    Borders,
    Border,
    Validation,
    Comment,
    Comments,
    CommentThreaded,
    CommentsThreaded,
    Author,
    Hyperlinks,
    Hyperlink,
    DocumentProperties,
    DocumentProperty,
    Shapes,
    ShapeRange,
    Shape,
    TextFrame,
    Characters,
    CellCharacters,
    FillFormat,
    LineFormat,
    ColorFormat,
    PivotCaches,
    PivotCache,
    PivotTables,
    PivotTable,
    PivotLayout,
    PivotFields,
    PivotField,
    PivotItems,
    PivotItem,
    ListObjects,
    ListObject,
    ListColumns,
    ListColumn,
    ListRows,
    ListRow,
    Form,
    Frame,
    Image,
    Picture,
    Controls,
    TextBox,
    ListBox,
    ComboBox,
    TabStrip,
    Tabs,
    Tab,
    MultiPage,
    Pages,
    Page,
    Toggle,
    SpinButton,
    ScrollBar,
    RefEdit,
    ReturnBoolean,
    ReturnInteger,
    ReturnSingle,
    CommandButton,
    Label,
    Control,
    Dictionary,
    StdFont,
    FileSystemObject,
    File,
    Folder,
    Files,
    Folders,
    TextStream,
    FileDialog,
    FileDialogFilters,
    FileDialogFilter,
    FileDialogSelectedItems,
    RegExp,
    Stream,
    Connection,
    Command,
    Recordset,
    Field,
    Parameter,
    Property,
    Error,
    Fields,
    Parameters,
    Properties,
    Errors,
    DOMDocument60,
    IXMLDOMElement,
    IXMLDOMAttribute,
    IXMLDOMCharacterData,
    IXMLDOMProcessingInstruction,
    IXMLDOMText,
    IXMLDOMNode,
    IXMLDOMNodeList,
    IXMLDOMNamedNodeMap,
    IXMLDOMParseError,
    RegExpMatches,
    RegExpMatch,
    RegExpSubMatches,
    Collection,
    Err,
}

#[derive(Clone, Copy)]
struct Member {
    returns_collection: bool,
    name: &'static str,
    result: Option<Kind>,
    detail: &'static str,
}

const fn member(name: &'static str, result: Kind) -> Member {
    method(name, result, "")
}

const fn method(name: &'static str, result: Kind, detail: &'static str) -> Member {
    Member {
        returns_collection: false,
        name,
        result: Some(result),
        detail,
    }
}

// The call consumes the arguments. Only a subsequent index selects an item.
const fn collection_method(name: &'static str, result: Kind, detail: &'static str) -> Member {
    Member { returns_collection: true, ..method(name, result, detail) }
}

const fn property(name: &'static str, detail: &'static str) -> Member {
    Member {
        returns_collection: false,
        name,
        result: None,
        detail,
    }
}

fn members(kind: Kind) -> &'static [Member] {
    use Kind::*;
    match kind {
        ReturnBoolean => const { &[property("Value", "Boolean")] },
        RefEdit => const { &[
            property("ControlSource", "String"),
            property("Name", "String"),
            property("Parent", "Object"),
            property("Text", "String"),
            property("Value", "String"),
            property("Enabled", "Boolean"),
            property("TabIndex", "Integer"),
            property("TabStop", "Boolean"),
            property("Visible", "Boolean"),
            property("Locked", "Boolean"),
            property("MaxLength", "Long"),
            property("TextLength", "Long"),
        ] },
        ReturnInteger => const { &[property("Value", "Integer")] },
        ReturnSingle => const { &[property("Value", "Single")] },
        StdFont => const { &[
            property("Name", "String"), property("Size", "Currency"),
            property("Bold", "Boolean"), property("Italic", "Boolean"),
            property("Underline", "Boolean"), property("Strikethrough", "Boolean"),
            property("Weight", "Integer"), property("Charset", "Integer"),
        ] },
        Stream => const { &[
            property("Charset", "String"), property("EOS", "Boolean"),
            property("LineSeparator", "LineSeparatorsEnum"), property("Mode", "ConnectModeEnum"),
            property("Position", "LongLong"), property("Size", "LongLong"),
            property("State", "ObjectStateEnum"), property("Type", "StreamTypeEnum"),
            property("Open", ""), property("Close", ""), property("Read", "Variant"),
            property("ReadText", "String"), property("Write", ""), property("WriteText", ""),
            property("SetEOS", ""), property("SkipLine", ""), property("Flush", ""),
            property("Cancel", ""),
        ] },
        Connection => const { &[
            member("Errors", Errors),
            member("Properties", Properties),
            member("Execute", Recordset),
            member("OpenSchema", Recordset),
            property("ConnectionString", "String"),
            property("Provider", "String"),
            property("Version", "String"),
            property("DefaultDatabase", "String"),
            property("Attributes", "Long"),
            property("ConnectionTimeout", "Long"),
            property("CommandTimeout", "Long"),
            property("State", "Long"),
            property("Mode", "ConnectModeEnum"),
            property("CursorLocation", "CursorLocationEnum"),
            property("IsolationLevel", "IsolationLevelEnum"),
            property("Open", ""),
            property("Close", ""),
            property("BeginTrans", ""),
            property("CommitTrans", ""),
            property("RollbackTrans", ""),
            property("Cancel", ""),
        ] },
        Command => const { &[
            member("ActiveConnection", Connection),
            member("Parameters", Parameters),
            member("Properties", Properties),
            member("Execute", Recordset),
            member("CreateParameter", Parameter),
            property("CommandText", "String"),
            property("CommandTimeout", "Long"),
            property("CommandType", "CommandTypeEnum"),
            property("Name", "String"),
            property("Prepared", "Boolean"),
            property("State", "Long"),
            property("Dialect", "String"),
            property("NamedParameters", "Boolean"),
            property("Cancel", ""),
        ] },
        Recordset => const { &[
            member("Fields", Fields),
            member("ActiveCommand", Command),
            member("ActiveConnection", Connection),
            member("Properties", Properties),
            member("Clone", Recordset),
            member("NextRecordset", Recordset),
            property("BOF", "Boolean"),
            property("EOF", "Boolean"),
            property("Bookmark", "Variant"),
            property("CacheSize", "Long"),
            property("CursorLocation", "CursorLocationEnum"),
            property("CursorType", "CursorTypeEnum"),
            property("EditMode", "EditModeEnum"),
            property("Filter", "Variant"),
            property("Index", "String"),
            property("LockType", "LockTypeEnum"),
            property("MarshalOptions", "MarshalOptionsEnum"),
            property("MaxRecords", "Long"),
            property("PageCount", "Long"),
            property("PageSize", "Long"),
            property("RecordCount", "Long"),
            property("Sort", "String"),
            property("Source", "Variant"),
            property("State", "Long"),
            property("Status", "Long"),
            property("StayInSync", "Boolean"),
            property("AbsolutePage", "PositionEnum"),
            property("AbsolutePosition", "PositionEnum"),
            property("Open", ""),
            property("Close", ""),
            property("AddNew", ""),
            property("Delete", ""),
            property("Update", ""),
            property("UpdateBatch", ""),
            property("CancelUpdate", ""),
            property("CancelBatch", ""),
            property("Cancel", ""),
            property("Move", ""),
            property("MoveFirst", ""),
            property("MoveLast", ""),
            property("MoveNext", ""),
            property("MovePrevious", ""),
            property("GetRows", ""),
            property("GetString", ""),
            property("Find", ""),
            property("Seek", ""),
            property("Supports", ""),
            property("Requery", ""),
            property("Resync", ""),
            property("CompareBookmarks", ""),
            property("Save", ""),
        ] },
        Field => const { &[
            member("Properties", Properties),
            property("ActualSize", "Long"),
            property("Attributes", "Long"),
            property("DefinedSize", "Long"),
            property("Name", "String"),
            property("NumericScale", "Byte"),
            property("OriginalValue", "Variant"),
            property("Precision", "Byte"),
            property("Status", "Long"),
            property("Type", "DataTypeEnum"),
            property("UnderlyingValue", "Variant"),
            property("Value", "Variant"),
            property("AppendChunk", ""),
            property("GetChunk", ""),
        ] },
        Parameter => const { &[
            member("Properties", Properties),
            property("Attributes", "Long"),
            property("Direction", "ParameterDirectionEnum"),
            property("Name", "String"),
            property("NumericScale", "Byte"),
            property("Precision", "Byte"),
            property("Size", "Long"),
            property("Type", "DataTypeEnum"),
            property("Value", "Variant"),
            property("AppendChunk", ""),
        ] },
        Property => const { &[
            property("Attributes", "Long"),
            property("Name", "String"),
            property("Type", "DataTypeEnum"),
            property("Value", "Variant"),
        ] },
        Error => const { &[
            property("Description", "String"),
            property("HelpContext", "Long"),
            property("HelpFile", "String"),
            property("NativeError", "Long"),
            property("Number", "Long"),
            property("Source", "String"),
            property("SQLState", "String"),
        ] },
        Fields => const { &[
            member("Item", Field),
            property("Count", "Long"),
            property("Append", ""),
            property("Delete", ""),
            property("Refresh", ""),
        ] },
        Parameters => const { &[
            member("Item", Parameter),
            property("Count", "Long"),
            property("Append", ""),
            property("Delete", ""),
            property("Refresh", ""),
        ] },
        Properties => const { &[
            member("Item", Property),
            property("Count", "Long"),
            property("Refresh", ""),
        ] },
        Errors => const { &[
            member("Item", Error),
            property("Count", "Long"),
            property("Clear", ""),
            property("Refresh", ""),
        ] },
        DOMDocument60 => const { &[
            property("nodeName", "String"), property("nodeValue", "Variant"),
            property("nodeType", "DOMNodeType"), property("nodeTypeString", "String"),
            property("hasChildNodes", "() As Boolean"),
            method("createComment", IXMLDOMCharacterData, "(data As String) As IXMLDOMComment"),
            method("createCDATASection", IXMLDOMText, "(data As String) As IXMLDOMCDATASection"),
            member("createDocumentFragment", IXMLDOMNode),
            method("createProcessingInstruction", IXMLDOMProcessingInstruction, "(target As String, data As String) As IXMLDOMProcessingInstruction"),
            method("insertBefore", IXMLDOMNode, "(newChild As IXMLDOMNode, refChild As Variant) As IXMLDOMNode"),
            method("replaceChild", IXMLDOMNode, "(newChild As IXMLDOMNode, oldChild As IXMLDOMNode) As IXMLDOMNode"),
            method("cloneNode", IXMLDOMNode, "(deep As Boolean) As IXMLDOMNode"),
            property("loadXML", "(bstrXML As String) As Boolean"),
            member("documentElement", IXMLDOMElement),
            member("parseError", IXMLDOMParseError),
            member("childNodes", IXMLDOMNodeList),
            member("firstChild", IXMLDOMNode),
            member("lastChild", IXMLDOMNode),
            collection_method("selectNodes", IXMLDOMNodeList, "(queryString As String) As IXMLDOMNodeList"),
            method("selectSingleNode", IXMLDOMNode, "(queryString As String) As IXMLDOMNode"),
            collection_method("getElementsByTagName", IXMLDOMNodeList, "(tagName As String) As IXMLDOMNodeList"),
            method("createElement", IXMLDOMElement, "(tagName As String) As IXMLDOMElement"),
            member("createTextNode", IXMLDOMText),
            member("createAttribute", IXMLDOMAttribute),
            member("appendChild", IXMLDOMNode),
            member("removeChild", IXMLDOMNode),
            property("getProperty", "(name As String) As Variant"),
            property("setProperty", "(name As String, value As Variant)"),
            property("xml", "String"), property("text", "String"),
            property("async", "Boolean"), property("preserveWhiteSpace", "Boolean"),
            property("resolveExternals", "Boolean"), property("validateOnParse", "Boolean"),
        ] },
        IXMLDOMAttribute => {
            static ATTR: std::sync::LazyLock<Vec<Member>> = std::sync::LazyLock::new(|| {
                let mut fields = members(IXMLDOMNode).to_vec();
                fields.extend([property("name", "String"), property("value", "Variant")]);
                fields
            });
            &ATTR
        }
        IXMLDOMProcessingInstruction => {
            static INSTRUCTION: std::sync::LazyLock<Vec<Member>> = std::sync::LazyLock::new(|| {
                let mut fields = members(IXMLDOMNode).to_vec();
                fields.extend([property("target", "String"), property("data", "String")]);
                fields
            });
            &INSTRUCTION
        }
        IXMLDOMCharacterData | IXMLDOMText => {
            static DATA: std::sync::LazyLock<Vec<Member>> = std::sync::LazyLock::new(|| {
                let mut fields = members(IXMLDOMNode).to_vec();
                fields.extend([
                    property("data", "String"), property("length", "Long"),
                    property("substringData", "(offset As Long, count As Long) As String"),
                    property("appendData", "(data As String)"),
                    property("insertData", "(offset As Long, data As String)"),
                    property("deleteData", "(offset As Long, count As Long)"),
                    property("replaceData", "(offset As Long, count As Long, data As String)"),
                    method("splitText", IXMLDOMText, "(offset As Long) As IXMLDOMText"),
                ]);
                fields
            });
            if kind == IXMLDOMText { &DATA } else { &DATA[..DATA.len() - 1] }
        }
        IXMLDOMNode | IXMLDOMElement => {
            const NODE: &[Member] = &[
                property("nodeName", "String"), property("nodeValue", "Variant"),
                property("nodeType", "DOMNodeType"), property("nodeTypeString", "String"),
                property("xml", "String"), property("text", "String"),
                property("namespaceURI", "String"), property("prefix", "String"),
                property("baseName", "String"), property("specified", "Boolean"),
                member("attributes", IXMLDOMNamedNodeMap),
                member("childNodes", IXMLDOMNodeList),
                member("firstChild", IXMLDOMNode), member("lastChild", IXMLDOMNode),
                member("previousSibling", IXMLDOMNode), member("nextSibling", IXMLDOMNode),
                member("parentNode", IXMLDOMNode), member("ownerDocument", DOMDocument60),
                member("appendChild", IXMLDOMNode), member("removeChild", IXMLDOMNode),
                member("insertBefore", IXMLDOMNode), member("replaceChild", IXMLDOMNode),
                member("cloneNode", IXMLDOMNode), property("hasChildNodes", "() As Boolean"),
                collection_method("selectNodes", IXMLDOMNodeList, "(queryString As String) As IXMLDOMNodeList"),
                method("selectSingleNode", IXMLDOMNode, "(queryString As String) As IXMLDOMNode"),
                property("tagName", "String"),
                property("getAttribute", "(name As String) As Variant"),
                method("getAttributeNode", IXMLDOMAttribute, "(name As String) As IXMLDOMAttribute"),
                method("setAttributeNode", IXMLDOMAttribute, "(DOMAttribute As IXMLDOMAttribute) As IXMLDOMAttribute"),
                method("removeAttributeNode", IXMLDOMAttribute, "(DOMAttribute As IXMLDOMAttribute) As IXMLDOMAttribute"),
                property("setAttribute", "(name As String, value As Variant)"),
                property("removeAttribute", "(name As String)"),
                collection_method("getElementsByTagName", IXMLDOMNodeList, "(tagName As String) As IXMLDOMNodeList"),
            ];
            if matches!(kind, IXMLDOMElement) { NODE } else { &NODE[..NODE.len() - 8] }
        }
        IXMLDOMNodeList | IXMLDOMNamedNodeMap => {
            const LIST: &[Member] = &[
                property("length", "Long"),
                method("item", IXMLDOMNode, "(index As Long) As IXMLDOMNode"),
                member("nextNode", IXMLDOMNode), property("reset", "()"),
                method("getNamedItem", IXMLDOMNode, "(name As String) As IXMLDOMNode"),
                method("setNamedItem", IXMLDOMNode, "(newItem As IXMLDOMNode) As IXMLDOMNode"),
                method("removeNamedItem", IXMLDOMNode, "(name As String) As IXMLDOMNode"),
                method("getQualifiedItem", IXMLDOMNode, "(baseName As String, namespaceURI As String) As IXMLDOMNode"),
                method("removeQualifiedItem", IXMLDOMNode, "(baseName As String, namespaceURI As String) As IXMLDOMNode"),
            ];
            if matches!(kind, IXMLDOMNamedNodeMap) { LIST } else { &LIST[..LIST.len() - 5] }
        }
        IXMLDOMParseError => const { &[
            property("errorCode", "Long"), property("reason", "String"),
            property("url", "String"), property("line", "Long"),
            property("linepos", "Long"), property("filepos", "Long"), property("srcText", "String"),
        ] },
        FileSystemObject => const { &[
            property("BuildPath", "(Path As String, Name As String) As String"),
            property("FileExists", "(FileSpec As String) As Boolean"),
            method("GetFile", File, "(FileSpec As String) As File"),
            property("FolderExists", "(FolderSpec As String) As Boolean"),
            method("GetFolder", Folder, "(FolderSpec As String) As Folder"),
            property("GetAbsolutePathName", "(PathSpec As String) As String"),
            property("GetBaseName", "(PathSpec As String) As String"),
            property("GetDriveName", "(PathSpec As String) As String"),
            property("GetExtensionName", "(PathSpec As String) As String"),
            property("GetFileName", "(PathSpec As String) As String"),
            property("GetParentFolderName", "(PathSpec As String) As String"),
            method("OpenTextFile", TextStream, "(FileName, [IOMode], [Create], [Format]) As TextStream"),
            method("CreateTextFile", TextStream, "(FileName, [Overwrite], [Unicode]) As TextStream"),
        ] },
        File => const { &[
            property("Name", "String"), property("Path", "String"),
            property("Size", "Variant"), property("Attributes", "Long"),
            member("ParentFolder", Folder),
            property("DateCreated", "Date"), property("DateLastAccessed", "Date"),
            property("DateLastModified", "Date"),
            method("OpenAsTextStream", TextStream, "([IOMode], [Format]) As TextStream"),
        ] },
        Folder => const { &[
            property("Name", "String"), property("Path", "String"), property("Attributes", "Long"),
            property("DateCreated", "Date"), property("DateLastAccessed", "Date"),
            property("DateLastModified", "Date"), member("ParentFolder", Folder),
            member("Files", Files), member("SubFolders", Folders),
        ] },
        Files => const { &[property("Count", "Long"), method("Item", File, "(Key As String) As File")] },
        Folders => const { &[property("Count", "Long"), method("Item", Folder, "(Key As String) As Folder")] },
        FileDialog => const { &[
            property("Title", "String"), property("ButtonName", "String"),
            property("InitialFileName", "String"), property("FilterIndex", "Long"),
            property("DialogType", "MsoFileDialogType"), property("AllowMultiSelect", "Boolean"),
            member("Filters", FileDialogFilters), member("SelectedItems", FileDialogSelectedItems),
            property("Show", "() As Long"),
        ] },
        FileDialogFilters => const { &[
            property("Count", "Long"), method("Item", FileDialogFilter, "(Index) As FileDialogFilter"),
            method("Add", FileDialogFilter, "(Description, Extensions, [Position]) As FileDialogFilter"),
            property("Delete", "([Filter])"), property("Clear", "()"),
        ] },
        FileDialogFilter => const { &[property("Description", "String"), property("Extensions", "String")] },
        FileDialogSelectedItems => const { &[property("Count", "Long"), property("Item", "(Index) As String")] },
        TextStream => const { &[
            property("AtEndOfLine", "Boolean"), property("AtEndOfStream", "Boolean"),
            property("Line", "Long"), property("Column", "Long"),
            property("Read", "(Characters As Long) As String"), property("ReadLine", "() As String"),
            property("ReadAll", "() As String"), property("Skip", "(Characters As Long)"),
            property("SkipLine", "()"), property("Close", "()"),
            property("Write", "(String As String)"), property("WriteLine", "([String As String])"),
            property("WriteBlankLines", "(Lines As Long)"),
        ] },
        Err => {
            const {
                &[
                    property("Number", "Long"),
                    property("Description", "String"),
                    property("Source", "String"),
                    property("HelpFile", "String"),
                    property("HelpContext", "Long"),
                    property("Raise", "Sub"),
                    property("Clear", "Sub"),
                ]
            }
        }
        Application => {
            const {
                &[
                    method("Workbooks", Workbooks, "([Index]) As Object"),
                    method("AddIns", AddIns, "([Index]) As Object"),
                    property("Caller", "([Index As Variant]) As Variant"),
                    property("Volatile", "([Volatile As Variant])"),
                    property("Run", "(Macro, [Arg1], …, [Arg30]) As Variant"),
                    property("OnTime", "(EarliestTime, Procedure, [LatestTime], [Schedule])"),
                    member("ActiveWorkbook", Workbook),
                    member("ActiveWindow", Window),
                    method("Windows", Windows, "([Index]) As Object"),
                    member("WorksheetFunction", WorksheetFunction),
                    member("ActiveSheet", Worksheet),
                    member("ActiveCell", Range),
                    member("Selection", Range),
                    member("Worksheets", Worksheets),
                    method("Sheets", Sheets, "([Index]) As Object"),
                    member("Names", Names),
                    member("Intersect", Range),
                    member("Union", Range),
                    property(
                        "InputBox",
                        "(Prompt, [Title], [Default], [Left], [Top], [HelpFile], [HelpContextID], [Type]) As Variant",
                    ),
                    property("OnKey", "(Key As String, [Procedure])"),
                    property("GetOpenFilename", "([FileFilter], [FilterIndex], [Title], [ButtonText], [MultiSelect]) As Variant"),
                    property("GetSaveAsFilename", "([InitialFilename], [FileFilter], [FilterIndex], [Title], [ButtonText]) As Variant"),
                    method("FileDialog", FileDialog, "(fileDialogType As MsoFileDialogType) As FileDialog"),
                    member("Range", Range),
                    member("Cells", Range),
                    member("Rows", Range),
                    member("Columns", Range),
                    property("Sum", "(Arg1, [Arg2], ...) As Variant"),
                    property("Average", "(Arg1, [Arg2], ...) As Variant"),
                    property("Count", "(Arg1, [Arg2], ...) As Variant"),
                    property("CountA", "(Arg1, [Arg2], ...) As Variant"),
                    property("Min", "(Arg1, [Arg2], ...) As Variant"),
                    property("Max", "(Arg1, [Arg2], ...) As Variant"),
                    property("SumIf", "(Arg1, Arg2, [Arg3]) As Variant"),
                    property("CountIf", "(Arg1, Arg2) As Variant"),
                    property("AverageIf", "(Arg1, Arg2, [Arg3]) As Variant"),
                    property("SumIfs", "(Arg1, Arg2, Arg3, ...) As Variant"),
                    property("CountIfs", "(Arg1, Arg2, ...) As Variant"),
                    property("AverageIfs", "(Arg1, Arg2, Arg3, ...) As Variant"),
                    property("Match", "(Arg1, Arg2, [Arg3]) As Variant"),
                    property("XMatch", "(Arg1, Arg2, [Arg3], [Arg4]) As Variant"),
                    property("Lookup", "(Arg1, Arg2, [Arg3]) As Variant"),
                    property(
                        "XLookup",
                        "([Arg1], Arg2, Arg3, [Arg4], [Arg5], [Arg6]) As Variant",
                    ),
                    property("VLookup", "(Arg1, Arg2, Arg3, [Arg4]) As Variant"),
                    property("HLookup", "(Arg1, Arg2, Arg3, [Arg4]) As Variant"),
                    property("Index", "(Arg1, [Arg2], [Arg3], [Arg4]) As Variant"),
                    property("Round", "(Arg1, Arg2) As Variant"),
                    property("RoundUp", "(Arg1, Arg2) As Variant"),
                    property("RoundDown", "(Arg1, Arg2) As Variant"),
                    property("Median", "(Arg1, [Arg2], ...) As Variant"),
                    property("Large", "(Arg1, Arg2) As Variant"),
                    property("Small", "(Arg1, Arg2) As Variant"),
                    property("CountBlank", "(Arg1) As Variant"),
                    property("AverageA", "(Arg1, [Arg2], ...) As Variant"),
                    property("MinA", "(Arg1, [Arg2], ...) As Variant"),
                    property("MaxA", "(Arg1, [Arg2], ...) As Variant"),
                    property("Product", "(Arg1, [Arg2], ...) As Variant"),
                    property("SumProduct", "(Arg1, [Arg2], ...) As Variant"),
                    property("Subtotal", "(Arg1, Arg2, [Arg3], ...) As Variant"),
                    property("Aggregate", "(Arg1, Arg2, Arg3, ...) As Variant"),
                    property("Find", "(Arg1, Arg2, [Arg3]) As Variant"),
                    property("Search", "(Arg1, Arg2, [Arg3]) As Variant"),
                    property("Clean", "(Arg1) As Variant"),
                    property("Trim", "(Arg1) As Variant"),
                    property("Proper", "(Arg1) As Variant"),
                    property("Rept", "(Arg1, Arg2) As Variant"),
                    property("Unichar", "(Arg1) As Variant"),
                    property("Unicode", "(Arg1) As Variant"),
                    property("Substitute", "(Arg1, Arg2, Arg3, [Arg4]) As Variant"),
                    property("Replace", "(Arg1, Arg2, Arg3, Arg4) As Variant"),
                    property("Text", "(Arg1, Arg2) As Variant"),
                    property("Base", "(Arg1, Arg2, [Arg3]) As Variant"),
                    property("Decimal", "(Arg1, Arg2) As Variant"),
                    property("Convert", "(Arg1, Arg2, Arg3) As Variant"),
                    property("NumberValue", "(Arg1, Arg2, Arg3) As Variant"),
                    property("Roman", "(Arg1, [Arg2]) As Variant"),
                    property("Transpose", "(Arg1) As Variant"),
                    property("MMult", "(Arg1, Arg2) As Variant"),
                    property("MInverse", "(Arg1) As Variant"),
                    property("MDeterm", "(Arg1) As Variant"),
                    property("MUnit", "(Arg1) As Variant"),
                    property("Pmt", "(Arg1, Arg2, Arg3, [Arg4], [Arg5]) As Double"),
                    property("IPmt", "(Arg1, Arg2, Arg3, Arg4, [Arg5], [Arg6]) As Double"),
                    property("PPmt", "(Arg1, Arg2, Arg3, Arg4, [Arg5], [Arg6]) As Double"),
                    property("Fv", "(Arg1, Arg2, Arg3, [Arg4], [Arg5]) As Double"),
                    property("Pv", "(Arg1, Arg2, Arg3, [Arg4], [Arg5]) As Double"),
                    property("NPer", "(Arg1, Arg2, Arg3, [Arg4], [Arg5]) As Double"),
                    property("Rate", "(Arg1, Arg2, Arg3, [Arg4], [Arg5], [Arg6]) As Double"),
                    property("Npv", "(Arg1, Arg2, …) As Double"),
                    property("Irr", "(Arg1, [Arg2]) As Double"),
                    property("MIrr", "(Arg1, Arg2, Arg3) As Double"),
                    property("Xirr", "(Arg1, Arg2, [Arg3]) As Double"),
                    property("Xnpv", "(Arg1, Arg2, Arg3) As Double"),
                    property("CumIPmt", "(Arg1, Arg2, Arg3, Arg4, Arg5, Arg6) As Double"),
                    property("CumPrinc", "(Arg1, Arg2, Arg3, Arg4, Arg5, Arg6) As Double"),
                    property("ISPmt", "(Arg1, Arg2, Arg3, Arg4) As Double"),
                    property("Effect", "(Arg1, Arg2) As Double"),
                    property("Nominal", "(Arg1, Arg2) As Double"),
                    property("SumSq", "(Arg1, …) As Double"),
                    property("GeoMean", "(Arg1, …) As Double"),
                    property("HarMean", "(Arg1, …) As Double"),
                    property("Correl", "(Arg1, Arg2) As Double"),
                    property("Pearson", "(Arg1, Arg2) As Double"),
                    property("Covar", "(Arg1, Arg2) As Double"),
                    property("Covariance_P", "(Arg1, Arg2) As Double"),
                    property("Covariance_S", "(Arg1, Arg2) As Double"),
                    property("Slope", "(Arg1, Arg2) As Double"),
                    property("Intercept", "(Arg1, Arg2) As Double"),
                    property("RSq", "(Arg1, Arg2) As Double"),
                    property("StEyx", "(Arg1, Arg2) As Double"),
                    property("Percentile", "(Arg1, Arg2) As Double"),
                    property("Percentile_Inc", "(Arg1, Arg2) As Double"),
                    property("Percentile_Exc", "(Arg1, Arg2) As Double"),
                    property("Quartile", "(Arg1, Arg2) As Double"),
                    property("Quartile_Inc", "(Arg1, Arg2) As Double"),
                    property("Quartile_Exc", "(Arg1, Arg2) As Double"),
                    property("Forecast", "(Arg1, Arg2, Arg3) As Double"),
                    property("Forecast_Linear", "(Arg1, Arg2, Arg3) As Double"),
                    property("Calculate", "Sub"),
                    property("CalculateFull", "Sub"),
                    property("CalculateFullRebuild", "Sub"),
                    property("Evaluate", "(Name) As Variant"),
                    property("ConvertFormula", "(Formula, FromReferenceStyle, [ToReferenceStyle], [ToAbsolute], [RelativeTo]) As Variant"),
                    property("Calculation", "XlCalculation"),
                    property("CalculateBeforeSave", "Boolean"),
                    property("Iteration", "Boolean"),
                    property("MaxIterations", "Long"),
                    property("MaxChange", "Double"),
                    property("EnableEvents", "Boolean"),
                    property("DisplayAlerts", "Boolean"),
                    property("StatusBar", "Variant"),
                    property("TextJoin", "(Arg1, Arg2, Arg3, [Arg4], ...) As Variant"),
                    property("Concat", "(Arg1, [Arg2], ...) As Variant"),
                    property("CutCopyMode", "XlCutCopyMode"),
                    property("Goto", "([Reference], [Scroll])"),
                    property("PreviousSelections", "([Index]) As Variant"),
                    property("International", "(Index As XlApplicationInternational) As Variant"),
                    property("UseSystemSeparators", "Boolean"),
                    property("DecimalSeparator", "String"),
                    property("ThousandsSeparator", "String"),
                    member("ThisWorkbook", Workbook),
                    property("ScreenUpdating", "Boolean"),
                    property("Cursor", "XlMousePointer"),
                    property("EnableCancelKey", "XlEnableCancelKey"),
                    property("DisplayStatusBar", "Boolean"),
                    property("DisplayFormulaBar", "Boolean"),
                    property("DisplayFullScreen", "Boolean"),
                    property("DisplayScrollBars", "Boolean"),
                    property("Interactive", "Boolean"),
                    property("AskToUpdateLinks", "Boolean"),
                    property("EnableAnimations", "Boolean"),
                    property("PrintCommunication", "Boolean"),
                    property("WindowState", "XlWindowState"),
                    property("Caption", "String"),
                    property("UserName", "String"),
                    property("OrganizationName", "String"),
                    property("Visible", "Boolean"),
                    property("Ready", "Boolean"),
                    property("Name", "String"),
                    property("Value", "String"),
                    property("Version", "String"),
                    property("Build", "Long"),
                    property("OperatingSystem", "String"),
                    property("Path", "String"),
                    property("LibraryPath", "String"),
                    property("StartupPath", "String"),
                    property("TemplatesPath", "String"),
                    property("DefaultFilePath", "String"),
                    property("StandardFont", "String"),
                    property("StandardFontSize", "Double"),
                    property("Wait", "(Time) As Boolean"),
                ]
            }
        }
        WorksheetFunction => {
            const {
                &[
                    member("Application", Application),
                    member("Parent", Application),
                    property("Creator", "XlCreator"),
                    property("WebService", "(Url As String) As Variant"),
                    property("Sum", "(Arg1, [Arg2], ...) As Double"),
                    property("Average", "(Arg1, [Arg2], ...) As Double"),
                    property("Count", "(Arg1, [Arg2], ...) As Double"),
                    property("CountA", "(Arg1, [Arg2], ...) As Double"),
                    property("Min", "(Arg1, [Arg2], ...) As Double"),
                    property("Max", "(Arg1, [Arg2], ...) As Double"),
                    property("SumIf", "(Arg1, Arg2, [Arg3]) As Double"),
                    property("CountIf", "(Arg1, Arg2) As Double"),
                    property("AverageIf", "(Arg1, Arg2, [Arg3]) As Double"),
                    property("SumIfs", "(Arg1, Arg2, Arg3, ...) As Double"),
                    property("CountIfs", "(Arg1, Arg2, ...) As Double"),
                    property("AverageIfs", "(Arg1, Arg2, Arg3, ...) As Double"),
                    property("Match", "(Arg1, Arg2, [Arg3]) As Double"),
                    property("XMatch", "(Arg1, Arg2, [Arg3], [Arg4]) As Variant"),
                    property("Lookup", "(Arg1, Arg2, [Arg3]) As Variant"),
                    property(
                        "XLookup",
                        "([Arg1], Arg2, Arg3, [Arg4], [Arg5], [Arg6]) As Variant",
                    ),
                    property("VLookup", "(Arg1, Arg2, Arg3, [Arg4]) As Variant"),
                    property("HLookup", "(Arg1, Arg2, Arg3, [Arg4]) As Variant"),
                    property("Index", "(Arg1, [Arg2], [Arg3], [Arg4]) As Variant"),
                    property("Round", "(Arg1, Arg2) As Double"),
                    property("RoundUp", "(Arg1, Arg2) As Double"),
                    property("RoundDown", "(Arg1, Arg2) As Double"),
                    property("MRound", "(Arg1, Arg2) As Double"),
                    property("Quotient", "(Arg1, Arg2) As Double"),
                    property("Median", "(Arg1, [Arg2], ...) As Double"),
                    property("StDev", "(Arg1, [Arg2], ...) As Double"),
                    property("StDev_S", "(Arg1, [Arg2], ...) As Double"),
                    property("StDevP", "(Arg1, [Arg2], ...) As Double"),
                    property("StDev_P", "(Arg1, [Arg2], ...) As Double"),
                    property("Var", "(Arg1, [Arg2], ...) As Double"),
                    property("Var_S", "(Arg1, [Arg2], ...) As Double"),
                    property("VarP", "(Arg1, [Arg2], ...) As Double"),
                    property("Var_P", "(Arg1, [Arg2], ...) As Double"),
                    property("Large", "(Arg1, Arg2) As Double"),
                    property("Small", "(Arg1, Arg2) As Double"),
                    property("CountBlank", "(Arg1) As Double"),
                    property("AverageA", "(Arg1, [Arg2], ...) As Double"),
                    property("MinA", "(Arg1, [Arg2], ...) As Double"),
                    property("MaxA", "(Arg1, [Arg2], ...) As Double"),
                    property("Product", "(Arg1, [Arg2], ...) As Double"),
                    property("SumProduct", "(Arg1, [Arg2], ...) As Double"),
                    property("Subtotal", "(Arg1, Arg2, [Arg3], ...) As Double"),
                    property("Aggregate", "(Arg1, Arg2, Arg3, ...) As Double"),
                    property("Find", "(Arg1, Arg2, [Arg3]) As Double"),
                    property("Search", "(Arg1, Arg2, [Arg3]) As Double"),
                    property("Clean", "(Arg1) As String"),
                    property("Trim", "(Arg1) As String"),
                    property("Proper", "(Arg1) As String"),
                    property("Rept", "(Arg1, Arg2) As String"),
                    property("Unichar", "(Arg1) As String"),
                    property("Unicode", "(Arg1) As Double"),
                    property("Substitute", "(Arg1, Arg2, Arg3, [Arg4]) As String"),
                    property("Replace", "(Arg1, Arg2, Arg3, Arg4) As String"),
                    property("Text", "(Arg1, Arg2) As String"),
                    property("Base", "(Arg1, Arg2, [Arg3]) As String"),
                    property("Days", "(Arg1, Arg2) As Double"),
                    property("EDate", "(Arg1, Arg2) As Double"),
                    property("EoMonth", "(Arg1, Arg2) As Double"),
                    property("WorkDay", "(Arg1, Arg2, [Arg3]) As Double"),
                    property("WorkDay_Intl", "(Arg1, Arg2, [Arg3], [Arg4]) As Double"),
                    property("NetworkDays", "(Arg1, Arg2, [Arg3]) As Double"),
                    property("NetworkDays_Intl", "(Arg1, Arg2, [Arg3], [Arg4]) As Double"),
                    property("IsNumber", "(Arg1) As Boolean"),
                    property("IsText", "(Arg1) As Boolean"),
                    property("IsNonText", "(Arg1) As Boolean"),
                    property("IsLogical", "(Arg1) As Boolean"),
                    property("IsError", "(Arg1) As Boolean"),
                    property("IsErr", "(Arg1) As Boolean"),
                    property("IsNA", "(Arg1) As Boolean"),
                    property("IsFormula", "(Arg1 As Range) As Boolean"),
                    property("Decimal", "(Arg1, Arg2) As Double"),
                    property("Convert", "(Arg1, Arg2, Arg3) As Double"),
                    property("NumberValue", "(Arg1, Arg2, Arg3) As Double"),
                    property("Roman", "(Arg1, [Arg2]) As String"),
                    property("Transpose", "(Arg1) As Variant"),
                    property("MMult", "(Arg1, Arg2) As Variant"),
                    property("MInverse", "(Arg1) As Variant"),
                    property("MDeterm", "(Arg1) As Double"),
                    property("MUnit", "(Arg1) As Variant"),
                ]
            }
        }
        Workbook => {
            const {
                &[
                    member("Application", Application),
                    member("ActiveSheet", Worksheet),
                    member("Worksheets", Worksheets),
                    method("Sheets", Sheets, "([Index]) As Object"),
                    method("Windows", Windows, "([Index]) As Object"),
                    member("Names", Names),
                    member("PivotCaches", PivotCaches),
                    member("IconSets", IconSets),
                    property("Name", "String"),
                    property("CodeName", "String"),
                    property("FullName", "String"),
                    property("FileFormat", "XlFileFormat"),
                    property("Saved", "Boolean"),
                    property("Date1904", "Boolean"),
                    property("PrecisionAsDisplayed", "Boolean"),
                    property("RunAutoMacros", "(Which As XlRunAutoMacro)"),
                    property("Save", "Sub"),
                    property("SaveCopyAs", "(FileName As String)"),
                    property("SaveAs", "(FileName, [FileFormat])"),
                    property("Close", "([SaveChanges], [FileName], [RouteWorkbook])"),
                    property("ReadOnly", "Boolean"),
                    property("LinkSources", "([Type]) As Variant"),
                    property("UpdateLink", "([Name], [Type])"),
                    property("BreakLink", "(Name, Type)"),
                    property("ChangeLink", "(Name, NewName, [Type])"),
                    property("ExportAsFixedFormat", FIXED_FORMAT_SIGNATURE),
                    property("PrintOut", "([From], [To], [Copies], [Preview], [ActivePrinter], [PrintToFile], [Collate], [PrToFileName], [IgnorePrintAreas])"),
                    property("PrintPreview", "([EnableChanges])"),
                    member("BuiltinDocumentProperties", DocumentProperties),
                    member("CustomDocumentProperties", DocumentProperties),
                    property("Colors", "([Index As Long]) As Variant"),
                    property("IsAddin", "Boolean"),
                    property("Path", "String"),
                    property("Protect", "([Password], [Structure], [Windows])"),
                    property("Unprotect", "([Password])"),
                    property("ProtectStructure", "Boolean"),
                    property("ProtectWindows", "Boolean"),
                ]
            }
        }
        AddIns => const { &[
            method("Add", AddIn, "(FileName As String, [CopyFile]) As AddIn"),
            method("Item", AddIn, "(Index) As AddIn"),
            property("Count", "Long"),
            member("Application", Application),
        ] },
        AddIn => const { &[
            property("Name", "String"),
            property("Title", "String"),
            property("Path", "String"),
            property("FullName", "String"),
            property("Installed", "Boolean"),
            property("IsOpen", "Boolean"),
            member("Application", Application),
        ] },
        Workbooks => {
            const {
                &[
                    method("Add", Workbook, "([Template]) As Workbook"),
                    method("Open", Workbook, "(FileName, [UpdateLinks], [ReadOnly]) As Workbook"),
                    property("OpenText", "(FileName, [Origin], [StartRow], [DataType], [TextQualifier], [ConsecutiveDelimiter], [Tab], [Semicolon], [Comma], [Space], [Other], [OtherChar], [FieldInfo], [TextVisualLayout], [DecimalSeparator], [ThousandsSeparator], [TrailingMinusNumbers], [Local])"),
                    method("Item", Workbook, "(Index) As Workbook"),
                    property("Count", "Long"),
                    property("Creator", "Long"),
                    member("Application", Application),
                    member("Parent", Application),
                ]
            }
        }
        Window => const {
            &[
                member("Application", Application),
                member("Parent", Workbook),
                member("ActiveSheet", Worksheet),
                member("ActiveCell", Range),
                member("Selection", Range),
                member("RangeSelection", Range),
                property("Caption", "String"),
                property("Creator", "Long"),
                property("Index", "Long"),
                property("WindowNumber", "Long"),
                property("Visible", "Boolean"),
                property("DisplayGridlines", "Boolean"),
                property("DisplayHeadings", "Boolean"),
                property("DisplayFormulas", "Boolean"),
                property("DisplayZeros", "Boolean"),
                property("DisplayRuler", "Boolean"),
                property("FreezePanes", "Boolean"),
                property("Split", "Boolean"),
                property("SplitRow", "Long"),
                property("SplitColumn", "Long"),
                property("Zoom", "Variant"),
                property("View", "XlWindowView"),
            ]
        },
        Windows => const {
            &[
                member("Application", Application),
                method("Item", Window, "(Index) As Window"),
                property("Creator", "Long"),
                property("Count", "Long"),
            ]
        },
        Sheets => const {
            &[
                member("Parent", Workbook),
                member("Application", Application),
                property("Count", "Long"),
                property("Creator", "Long"),
                method("Item", Worksheet, "(Index) As Object"),
                method("Add", Worksheet, "([Before], [After], [Count], [Type]) As Object"),
            ]
        },
        Worksheets => {
            const {
                &[
                    member("Item", Worksheet),
                    member("Add", Worksheet),
                    member("Parent", Workbook),
                    member("Application", Application),
                    property("Count", "Long"),
                ]
            }
        }
        Outline => const { &[
            member("Parent", Worksheet),
            member("Application", Application),
            property("Creator", "Long"),
            property("ShowLevels", "([RowLevels], [ColumnLevels])"),
            property("SummaryColumn", "XlSummaryColumn"),
            property("SummaryRow", "XlSummaryRow"),
        ] },
        PageSetup => {
            const { &[
                property("Orientation", "XlPageOrientation"),
                property("Order", "XlOrder"),
                property("PrintErrors", "XlPrintErrors"),
                property("PrintQuality", "([Index]) As Variant"),
                property("PaperSize", "XlPaperSize"),
                property("PrintArea", "String"),
                property("PrintTitleRows", "String"),
                property("PrintTitleColumns", "String"),
                property("LeftHeader", "String"),
                property("CenterHeader", "String"),
                property("RightHeader", "String"),
                property("LeftFooter", "String"),
                property("CenterFooter", "String"),
                property("RightFooter", "String"),
                member("LeftHeaderPicture", Graphic),
                member("CenterHeaderPicture", Graphic),
                member("RightHeaderPicture", Graphic),
                member("LeftFooterPicture", Graphic),
                member("CenterFooterPicture", Graphic),
                member("RightFooterPicture", Graphic),
                member("Parent", Worksheet),
                member("Application", Application),
            ] }
        }
        Graphic => {
            const { &[
                property("FileName", "String"),
                property("Width", "Single"),
                property("Height", "Single"),
                property("LockAspectRatio", "MsoTriState"),
                property("ColorType", "MsoPictureColorType"),
                property("Brightness", "Single"),
                property("Contrast", "Single"),
                property("CropLeft", "Single"),
                property("CropRight", "Single"),
                property("CropTop", "Single"),
                property("CropBottom", "Single"),
                member("Parent", PageSetup),
                member("Application", Application),
            ] }
        }
        Worksheet => {
            const {
                &[
                    member("PageSetup", PageSetup),
                    member("Outline", Outline),
                    member("Sort", Sort),
                    property("ConsolidationFunction", "XlConsolidationFunction"),
                    property("ConsolidationOptions", "Variant"),
                    property("ConsolidationSources", "Variant"),
                    member("Application", Application),
                    member("Parent", Workbook),
                    property("ExportAsFixedFormat", FIXED_FORMAT_SIGNATURE),
                    property("PrintOut", "([From], [To], [Copies], [Preview], [ActivePrinter], [PrintToFile], [Collate], [PrToFileName], [IgnorePrintAreas])"),
                    property("PrintPreview", "([EnableChanges])"),
                    member("Cells", Range),
                    member("Range", Range),
                    member("UsedRange", Range),
                    method("ChartObjects", ChartObjects, "([Index]) As Object"),
                    member("Names", Names),
                    method("Comments", Comments, "([Index]) As Object"),
                    method("CommentsThreaded", CommentsThreaded, "([Index]) As Object"),
                    method("Hyperlinks", Hyperlinks, "([Index]) As Object"),
                    method("ListObjects", ListObjects, "([Index]) As Object"),
                    method("PivotTables", PivotTables, "([Index]) As Object"),
                    member("Shapes", Shapes),
                    member("Rows", Range),
                    member("Columns", Range),
                    property("Name", "String"),
                    property("CodeName", "String"),
                    property("Index", "Long"),
                    property("Move", "([Before], [After])"),
                    property("Copy", "([Before], [After])"),
                    property("Delete", "Boolean"),
                    property("Paste", "([Destination], [Link])"),
                    property("Evaluate", "(Name) As Variant"),
                    property("Activate", "Sub"),
                    property("Calculate", "Sub"),
                    property("ResetAllPageBreaks", "Sub"),
                    property("Protect", "([Password], [DrawingObjects], [Contents], …)"),
                    property("Unprotect", "([Password])"),
                    property("ProtectContents", "Boolean"),
                    member("Protection", WorksheetProtection),
                    property("StandardHeight", "Double"),
                    property("StandardWidth", "Double"),
                    member("Next", Worksheet),
                    member("Previous", Worksheet),
                    member("Tab", WorksheetTab),
                    property("AutoFilterMode", "Boolean"),
                    member("AutoFilter", AutoFilter),
                    property("FilterMode", "Boolean"),
                    property("ShowAllData", "()"),
                    property("ProtectDrawingObjects", "Boolean"),
                    property("ProtectScenarios", "Boolean"),
                    property("EnableSelection", "XlEnableSelection"),
                ]
            }
        }
        WorksheetProtection => {
            const {
                &[
                    member("AllowEditRanges", AllowEditRanges),
                    property("AllowDeletingColumns", "Boolean"),
                    property("AllowDeletingRows", "Boolean"),
                    property("AllowFiltering", "Boolean"),
                    property("AllowFormattingCells", "Boolean"),
                    property("AllowFormattingColumns", "Boolean"),
                    property("AllowFormattingRows", "Boolean"),
                    property("AllowInsertingColumns", "Boolean"),
                    property("AllowInsertingHyperlinks", "Boolean"),
                    property("AllowInsertingRows", "Boolean"),
                    property("AllowSorting", "Boolean"),
                    property("AllowUsingPivotTables", "Boolean"),
                ]
            }
        }
        AllowEditRanges => {
            const {
                &[
                    property("Count", "Long"),
                    method("Item", AllowEditRange, "(Index) As AllowEditRange"),
                    method("Add", AllowEditRange, "(Title, Range, [Password]) As AllowEditRange"),
                ]
            }
        }
        AllowEditRange => {
            const {
                &[
                    property("Title", "String"),
                    member("Range", Range),
                    property("Delete", "Sub"),
                    property("ChangePassword", "(Password As String)"),
                ]
            }
        }
        WorksheetTab => {
            const {
                &[
                    member("Application", Application),
                    member("Parent", Worksheet),
                    property("Creator", "Long"),
                    property("Color", "Variant"),
                    property("ColorIndex", "Variant"),
                ]
            }
        }
        AutoFilter => {
            const {
                &[
                    member("Application", Application),
                    property("Parent", "Object"),
                    member("Range", Range),
                    method("Filters", Filters, "([Index]) As Object"),
                    property("FilterMode", "Boolean"),
                    property("ShowAllData", "()"),
                    property("ApplyFilter", "()"),
                ]
            }
        }
        Sort => const { &[
            member("SortFields", SortFields),
            member("Rng", Range),
            property("Header", "XlYesNoGuess"),
            property("Orientation", "XlSortOrientation"),
            property("MatchCase", "Boolean"),
            property("SortMethod", "XlSortMethod"),
            property("SetRange", "(Rng As Range)"),
            property("Apply", "()"),
        ] },
        SortFields => const { &[
            method("Item", SortField, "(Index) As SortField"),
            method("Add", SortField, "(Key, [SortOn], [Order], [CustomOrder], [DataOption]) As SortField"),
            method("Add2", SortField, "(Key, [SortOn], [Order], [CustomOrder], [DataOption], [SubField]) As SortField"),
            property("Count", "Long"),
            property("Clear", "()"),
        ] },
        SortField => const { &[
            member("Key", Range),
            property("Order", "XlSortOrder"),
            property("SortOn", "XlSortOn"),
            property("DataOption", "XlSortDataOption"),
            property("CustomOrder", "Variant"),
            property("Priority", "Long"),
            member("SortOnValue", SortOnValue),
            property("SetIcon", "(Icon As Icon)"),
            property("Delete", "()"),
        ] },
        SortOnValue => const { &[property("Color", "Long")] },
        Filters => {
            const {
                &[
                    member("Application", Application),
                    member("Parent", AutoFilter),
                    method("Item", Filter, "(Index) As Filter"),
                    property("Count", "Long"),
                ]
            }
        }
        Filter => {
            const {
                &[
                    member("Application", Application),
                    member("Parent", Filters),
                    property("On", "Boolean"),
                    property("Operator", "XlAutoFilterOperator"),
                    property("Criteria1", "Variant"),
                    property("Criteria2", "Variant"),
                ]
            }
        }
        ChartObjects => {
            const {
                &[
                    member("Application", Application),
                    member("Parent", Worksheet),
                    member("ShapeRange", ShapeRange),
                    method("Item", ChartObject, "(Index) As ChartObject"),
                    method(
                        "Add",
                        ChartObject,
                        "(Left, Top, Width, Height) As ChartObject",
                    ),
                    property("Delete", "() As Variant"),
                    property("Count", "Long"),
                    property("Creator", "Long"),
                ]
            }
        }
        ChartObject => {
            const {
                &[
                    member("Application", Application),
                    member("Parent", Worksheet),
                    member("ShapeRange", ShapeRange),
                    member("TopLeftCell", Range),
                    member("BottomRightCell", Range),
                    member("Chart", Chart),
                    property("Delete", "() As Variant"),
                    property("Creator", "Long"),
                    property("Name", "String"),
                    property("Index", "Long"),
                    property("Left", "Double"),
                    property("Top", "Double"),
                    property("Width", "Double"),
                    property("Height", "Double"),
                    property("Visible", "Boolean"),
                    property("PrintObject", "Boolean"),
                    property("Placement", "XlPlacement"),
                ]
            }
        }
        Chart => {
            const {
                &[
                    member("Application", Application),
                    property("ApplyDataLabels", "([Type], [LegendKey], [AutoText], [HasLeaderLines], [ShowSeriesName], [ShowCategoryName], [ShowValue], [ShowPercentage], [ShowBubbleSize], [Separator])"),
                    property("ChartType", "XlChartType"),
                    property("Evaluate", "(Name As Variant) As Variant"),
                    member("Parent", ChartObject),
                    member("ChartTitle", ChartTitle),
                    member("ChartArea", ChartArea),
                    member("PlotArea", PlotArea),
                    member("Legend", Legend),
                    member("PivotLayout", PivotLayout),
                    method("SeriesCollection", SeriesCollection, "([Index]) As Object"),
                    method("ChartGroups", ChartGroups, "([Index]) As Object"),
                    method("AreaGroups", ChartGroups, "([Index]) As Object"),
                    method("BarGroups", ChartGroups, "([Index]) As Object"),
                    method("ColumnGroups", ChartGroups, "([Index]) As Object"),
                    method("DoughnutGroups", ChartGroups, "([Index]) As Object"),
                    method("LineGroups", ChartGroups, "([Index]) As Object"),
                    method("PieGroups", ChartGroups, "([Index]) As Object"),
                    method("RadarGroups", ChartGroups, "([Index]) As Object"),
                    method("XYGroups", ChartGroups, "([Index]) As Object"),
                    member("Pie3DGroup", ChartGroup),
                    member("SurfaceGroup", ChartGroup),
                    method(
                        "Axes",
                        Axes,
                        "([Type As XlAxisType], [AxisGroup As XlAxisGroup]) As Object",
                    ),
                    property("Creator", "Long"),
                    property("Name", "String"),
                    property("HasAxis", "(Index1, [Index2]) As Variant"),
                    property("HasTitle", "Boolean"),
                    property("HasLegend", "Boolean"),
                    property("HasDataTable", "Boolean"),
                    member("DataTable", DataTable),
                    property("PlotVisibleOnly", "Boolean"),
                    property("PlotBy", "Long"),
                    property("DisplayBlanksAs", "XlDisplayBlanksAs"),
                    property("SetSourceData", "(Source As Range, [PlotBy As XlRowCol])"),
                ]
            }
        }
        DataTable => const { &[
            member("Application", Application),
            member("Parent", Chart),
            property("Creator", "Long"),
            property("HasBorderHorizontal", "Boolean"),
            property("HasBorderVertical", "Boolean"),
            property("HasBorderOutline", "Boolean"),
            property("AutoText", "Boolean"),
            property("ShowLegendKey", "Boolean"),
            property("Delete", "Sub"),
        ] },
        ChartTitle => {
            const {
                &[
                    member("Application", Application),
                    member("Parent", Chart),
                    member("Font", Font),
                    property("Creator", "Long"),
                    property("Caption", "String"),
                    property("Text", "String"),
                ]
            }
        }
        Legend => {
            const {
                &[
                    member("Application", Application),
                    member("Parent", Chart),
                    member("Font", Font),
                    property("Creator", "Long"),
                    property("Position", "XlLegendPosition"),
                ]
            }
        }
        ChartGroups => const { &[
            member("Application", Application),
            member("Parent", Chart),
            method("Item", ChartGroup, "(Index) As ChartGroup"),
            property("Count", "Long"),
            property("Creator", "Long"),
        ] },
        ChartGroup => const { &[
            member("Application", Application),
            member("Parent", Chart),
            method("SeriesCollection", SeriesCollection, "([Index]) As Object"),
            property("GapWidth", "Long"),
            property("Overlap", "Long"),
            property("FirstSliceAngle", "Long"),
            property("DoughnutHoleSize", "Long"),
            property("BubbleScale", "Long"),
            property("SecondPlotSize", "Long"),
            property("Creator", "Long"),
        ] },
        SeriesCollection => {
            const {
                &[
                    member("Application", Application),
                    member("Parent", Chart),
                    method("Item", Series, "(Index) As Series"),
                    method("NewSeries", Series, "() As Series"),
                    property("Count", "Long"),
                    property("Creator", "Long"),
                ]
            }
        }
        Series => {
            const {
                &[
                    member("Application", Application),
                    member("Parent", Chart),
                    property("Creator", "Long"),
                    property("Name", "String"),
                    property("PlotOrder", "Long"),
                    property("MarkerStyle", "XlMarkerStyle"),
                    property("MarkerSize", "Long"),
                    property("Formula", "String"),
                    property("FormulaLocal", "String"),
                    property("FormulaR1C1", "String"),
                    property("FormulaR1C1Local", "String"),
                    property("Values", "Variant"),
                    property("XValues", "Variant"),
                    property("BubbleSizes", "Variant"),
                    method("Points", Points, "([Index]) As Object"),
                    method("DataLabels", DataLabels, "([Index]) As Object"),
                    property("HasDataLabels", "Boolean"),
                    property("HasLeaderLines", "Boolean"),
                    property("ApplyDataLabels", "([Type], [LegendKey], [AutoText], [HasLeaderLines], [ShowSeriesName], [ShowCategoryName], [ShowValue], [ShowPercentage], [ShowBubbleSize], [Separator])"),
                ]
            }
        }
        Points => const { &[
            method("Item", Point, "(Index) As Point"),
            property("Count", "Long"),
            member("Parent", Series),
        ] },
        DataLabels => const { &[
            method("Item", DataLabel, "(Index) As DataLabel"),
            member("Application", Application),
            member("Parent", Series),
            property("Count", "Long"),
            property("Delete", "Sub"),
            property("ShowValue", "Boolean"),
            property("ShowSeriesName", "Boolean"),
            property("ShowCategoryName", "Boolean"),
            property("ShowPercentage", "Boolean"),
            property("ShowLegendKey", "Boolean"),
            property("ShowBubbleSize", "Boolean"),
            property("Separator", "String"),
            property("NumberFormat", "String"),
            property("NumberFormatLinked", "Boolean"),
            property("Position", "XlDataLabelPosition"),
        ] },
        DataLabel => const { &[
            member("Application", Application),
            member("Parent", Point),
            property("Text", "String"),
            property("Caption", "String"),
            property("AutoText", "Boolean"),
            property("ShowValue", "Boolean"),
            property("ShowSeriesName", "Boolean"),
            property("ShowCategoryName", "Boolean"),
            property("ShowPercentage", "Boolean"),
            property("ShowLegendKey", "Boolean"),
            property("ShowBubbleSize", "Boolean"),
            property("Position", "XlDataLabelPosition"),
            property("Delete", "Sub"),
        ] },
        Point => const { &[
            member("Format", ChartFormat),
            member("DataLabel", DataLabel),
            property("HasDataLabel", "Boolean"),
            member("Parent", Series),
        ] },
        ChartFormat => const { &[member("Fill", FillFormat), member("Parent", Point)] },
        Axes => {
            const {
                &[
                    member("Application", Application),
                    member("Parent", Chart),
                    method(
                        "Item",
                        Axis,
                        "(Type As XlAxisType, [AxisGroup As XlAxisGroup]) As Axis",
                    ),
                    property("Count", "Long"),
                    property("Creator", "Long"),
                ]
            }
        }
        Axis => {
            const {
                &[
                    member("Application", Application),
                    member("Parent", Chart),
                    property("Creator", "Long"),
                    property("Delete", "()"),
                    property("Type", "XlAxisType"),
                    property("AxisGroup", "XlAxisGroup"),
                    property("ReversePlotOrder", "Boolean"),
                    property("Crosses", "Long"),
                    property("CrossesAt", "Double"),
                    property("ScaleType", "XlScaleType"),
                    property("LogBase", "Double"),
                    property("HasMajorGridlines", "Boolean"),
                    property("HasMinorGridlines", "Boolean"),
                    property("HasTitle", "Boolean"),
                    member("AxisTitle", AxisTitle),
                    member("MajorGridlines", Gridlines),
                    member("MinorGridlines", Gridlines),
                    member("TickLabels", TickLabels),
                ]
            }
        }
        AxisTitle => {
            const {
                &[
                    member("Application", Application),
                    member("Parent", Axis),
                    property("Creator", "Long"),
                    property("Text", "String"),
                    property("Caption", "String"),
                    property("Delete", "() As Variant"),
                ]
            }
        }
        Gridlines => {
            const {
                &[
                    member("Application", Application),
                    member("Parent", Axis),
                    member("Border", Border),
                    property("Creator", "Long"),
                    property("Delete", "() As Variant"),
                ]
            }
        }
        TickLabels => {
            const {
                &[
                    member("Application", Application),
                    member("Parent", Axis),
                    member("Font", Font),
                    property("Creator", "Long"),
                    property("NumberFormat", "String"),
                ]
            }
        }
        ChartArea | PlotArea => {
            const {
                &[
                    member("Application", Application),
                    member("Parent", Chart),
                    member("Interior", Interior),
                    property("Creator", "Long"),
                ]
            }
        }
        Names => {
            const {
                &[
                    method("Item", Name, "(Index) As Name"),
                    method("Add", Name, "(Name, RefersTo) As Name"),
                    member("Application", Application),
                    property("Count", "Long"),
                ]
            }
        }
        Name => {
            const {
                &[
                    property("Name", "String"),
                    property("NameLocal", "String"),
                    property("RefersTo", "String"),
                    property("RefersToLocal", "String"),
                    property("RefersToR1C1", "String"),
                    property("RefersToR1C1Local", "String"),
                    property("Value", "String"),
                    member("RefersToRange", Range),
                    property("Visible", "Boolean"),
                    property("Delete", "Sub"),
                    member("Application", Application),
                ]
            }
        }
        Range => {
            const {
                &[
                    member("Areas", Areas),
                    method("Characters", CellCharacters, "([Start], [Length]) As Characters"),
                    property("ExportAsFixedFormat", FIXED_FORMAT_SIGNATURE),
                    member("DisplayFormat", DisplayFormat),
                    method("FormatConditions", FormatConditions, "([Index]) As Object"),
                    member("PivotTable", PivotTable),
                    member("Font", Font),
                    member("Interior", Interior),
                    member("Borders", Borders),
                    member("Validation", Validation),
                    method("Item", Range, "(RowIndex, [ColumnIndex]) As Range"),
                    method("Range", Range, "(Cell1, [Cell2]) As Range"),
                    member("Name", Name),
                    member("Cells", Range),
                    member("Rows", Range),
                    member("Columns", Range),
                    member("Parent", Worksheet),
                    member("Worksheet", Worksheet),
                    member("Application", Application),
                    method("Offset", Range, "([RowOffset], [ColumnOffset]) As Range"),
                    method("Resize", Range, "([RowSize], [ColumnSize]) As Range"),
                    method("End", Range, "(Direction As XlDirection) As Range"),
                    property(
                        "Sort",
                        "([Key1], [Order1], [Key2], [Order2], [Header], …) As Variant",
                    ),
                    property("Row", "Long"),
                    property("Column", "Long"),
                    method(
                        "Find",
                        Range,
                        "(What, [After], [LookIn], [LookAt], [SearchOrder], [SearchDirection], [MatchCase], [MatchByte], [SearchFormat]) As Range",
                    ),
                    method("FindNext", Range, "([After]) As Range"),
                    method("FindPrevious", Range, "([After]) As Range"),
                    method("SpecialCells", Range, "(Type, [Value]) As Range"),
                    property(
                        "Address",
                        "([RowAbsolute], [ColumnAbsolute], [ReferenceStyle], [External], [RelativeTo]) As String",
                    ),
                    property(
                        "AddressLocal",
                        "([RowAbsolute], [ColumnAbsolute], [ReferenceStyle], [External], [RelativeTo]) As String",
                    ),
                    property("Value", "Variant"),
                    property("Value2", "Variant"),
                    property("Formula", "Variant"),
                    property("FormulaR1C1", "Variant"),
                    property("HasFormula", "Variant"),
                    property("HasArray", "Variant"),
                    member("CurrentArray", Range),
                    property("FormulaArray", "Variant"),
                    property("Formula2", "Variant"),
                    property("Formula2R1C1", "Variant"),
                    property("FormulaLocal", "Variant"),
                    property("Formula2Local", "Variant"),
                    property("FormulaR1C1Local", "Variant"),
                    property("Formula2R1C1Local", "Variant"),
                    property(
                        "AutoFill",
                        "(Destination As Range, [Type As XlAutoFillType]) As Variant",
                    ),
                    property(
                        "AutoFilter",
                        "([Field], [Criteria1], [Operator], [Criteria2], [SubField], [VisibleDropDown]) As Variant",
                    ),
                    property(
                        "AdvancedFilter",
                        "(Action As XlFilterAction, [CriteriaRange], [CopyToRange], [Unique]) As Variant",
                    ),
                    property("Consolidate", "([Sources], [Function], [TopRow], [LeftColumn], [CreateLinks])"),
                    property("RemoveDuplicates", "(Columns, [Header As XlYesNoGuess])"),
                    property("Delete", "(Shift As XlDeleteShiftDirection) As Variant"),
                    property(
                        "Insert",
                        "(Shift As XlInsertShiftDirection, [CopyOrigin As XlInsertFormatOrigin]) As Variant",
                    ),
                    property("NoteText", "([Text], [Start], [Length]) As String"),
                    member("Comment", Comment),
                    member("CommentThreaded", CommentThreaded),
                    method("Hyperlinks", Hyperlinks, "([Index]) As Object"),
                    member("ListObject", ListObject),
                    method("AddComment", Comment, "([Text]) As Comment"),
                    property("FillDown", "() As Variant"),
                    method("RowDifferences", Range, "(Comparison As Range) As Range"),
                    method("ColumnDifferences", Range, "(Comparison As Range) As Range"),
                    property("FillUp", "() As Variant"),
                    property("FillLeft", "() As Variant"),
                    property("FillRight", "() As Variant"),
                    member("Precedents", Range),
                    property("Subtotal", "(GroupBy, Function, TotalList, [Replace], [PageBreaks], [SummaryBelowData])"),
                    property("RemoveSubtotal", "Sub"),
                    member("DirectPrecedents", Range),
                    member("Dependents", Range),
                    member("DirectDependents", Range),
                    property("HasSpill", "Variant"),
                    member("SpillParent", Range),
                    member("SpillingToRange", Range),
                    property("Locked", "Variant"),
                    property("FormulaHidden", "Variant"),
                    property("Hidden", "Variant"),
                    property("OutlineLevel", "Variant"),
                    property("AutoOutline", "()"),
                    property("ClearOutline", "()"),
                    property("ShowDetail", "Variant"),
                    property("Group", "Sub"),
                    property("Ungroup", "Sub"),
                    property("Top", "Variant"),
                    property("Left", "Variant"),
                    property("Width", "Variant"),
                    property("Height", "Variant"),
                    property("RowHeight", "Variant"),
                    property("ColumnWidth", "Variant"),
                    property("UseStandardHeight", "Variant"),
                    property("UseStandardWidth", "Variant"),
                    property("AutoFit", "Sub"),
                    member("EntireRow", Range),
                    member("EntireColumn", Range),
                    member("MergeArea", Range),
                    member("CurrentRegion", Range),
                    member("Next", Range),
                    member("Previous", Range),
                    property("MergeCells", "Variant"),
                    property("PageBreak", "Long"),
                    property("Merge", "([Across])"),
                    property("GoalSeek", "(Goal, ChangingCell As Range) As Boolean"),
                    property("Table", "(Optional RowInput As Range, Optional ColumnInput As Range) As Variant"),
                    property(
                        "TextToColumns",
                        "([Destination], [DataType], [TextQualifier], [ConsecutiveDelimiter], [Tab], [Semicolon], [Comma], [Space], [Other], [OtherChar], [FieldInfo], [DecimalSeparator], [ThousandsSeparator], [TrailingMinusNumbers]) As Variant",
                    ),
                    property(
                        "BorderAround",
                        "([LineStyle], [Weight], [ColorIndex], [Color], [ThemeColor]) As Variant",
                    ),
                    property("Cut", "([Destination]) As Variant"),
                    property("Copy", "([Destination]) As Variant"),
                    property(
                        "PasteSpecial",
                        "([Paste], [Operation], [SkipBlanks], [Transpose]) As Variant",
                    ),
                    property("UnMerge", "Sub"),
                    property("NumberFormat", "Variant"),
                    property("NumberFormatLocal", "Variant"),
                    property("HorizontalAlignment", "Variant"),
                    property("VerticalAlignment", "Variant"),
                    property("WrapText", "Variant"),
                    property("ShrinkToFit", "Variant"),
                    property("IndentLevel", "Variant"),
                    property("InsertIndent", "(InsertAmount As Long)"),
                    property("Orientation", "Variant"),
                    property("Text", "Variant"),
                    property(
                        "Address",
                        "([RowAbsolute], [ColumnAbsolute], [ReferenceStyle], [External], [RelativeTo]) As String",
                    ),
                    property("Count", "Long"),
                    property("CountLarge", "Variant"),
                    property("Calculate", "Sub"),
                    property("CalculateRowMajorOrder", "Sub"),
                    property("Clear", "Sub"),
                    property("ClearContents", "Sub"),
                    property("CopyFromRecordset", "Long"),
                    property("ListNames", "() As Variant"),
                    property("CreateNames", "([Top], [Left], [Bottom], [Right]) As Variant"),
                    property("ClearComments", "Sub"),
                    property("ClearNotes", "Sub"),
                    property("ClearHyperlinks", "Sub"),
                    property("Select", "Sub"),
                    property("Activate", "Sub"),
                    property("ClearFormats", "Sub"),
                ]
            }
        }
        FormatConditions => {
            const {
                &[
                    method("Add", FormatCondition, "(Type, [Operator], [Formula1], [Formula2]) As FormatCondition"),
                    method("AddColorScale", ColorScale, "(ColorScaleType As Long) As ColorScale"),
                    method("AddDatabar", Databar, "() As Databar"),
                    method("AddIconSetCondition", IconSetCondition, "() As IconSetCondition"),
                    method("Item", FormatCondition, "(Index) As FormatCondition"),
                    member("AddTop10", Top10),
                    member("AddAboveAverage", AboveAverage),
                    member("AddUniqueValues", UniqueValues),
                    property("Count", "Long"),
                    property("Delete", "Sub"),
                    member("Parent", Range),
                    member("Application", Application),
                ]
            }
        }
        IconSetCondition => const { &[
            member("AppliesTo", Range),
            member("IconSet", IconSet),
            member("IconCriteria", IconCriteria),
            property("ReverseOrder", "Boolean"),
            property("ShowIconOnly", "Boolean"),
            property("Priority", "Long"),
            property("StopIfTrue", "Boolean"),
            property("Type", "XlFormatConditionType"),
            property("Delete", "Sub"),
            property("ModifyAppliesToRange", "(Range As Range)"),
            property("SetFirstPriority", "Sub"),
            property("SetLastPriority", "Sub"),
        ] },
        IconSets => const { &[
            method("Item", IconSet, "(Index) As IconSet"),
            property("Count", "Long"),
            member("Parent", Workbook),
        ] },
        IconSet => const { &[
            property("Count", "Long"),
            property("ID", "XlIconSet"),
            method("Item", Icon, "(Index) As Icon"),
            member("Parent", IconSets),
        ] },
        Icon => const { &[
            property("Index", "Long"),
            property("ID", "XlIcon"),
            member("Parent", IconSet),
        ] },
        IconCriteria => const { &[
            property("Count", "Long"),
            method("Item", IconCriterion, "(Index) As IconCriterion"),
        ] },
        IconCriterion => const { &[
            property("Icon", "XlIcon"),
            property("Index", "Long"),
            property("Operator", "Long"),
            property("Type", "XlConditionValueTypes"),
            property("Value", "Variant"),
        ] },
        Top10 => {
            const {
                &[
                    property("Rank", "Long"),
                    property("Percent", "Boolean"),
                    property("TopBottom", "XlTopBottom"),
                    member("AppliesTo", Range),
                    member("Font", Font),
                    member("Interior", Interior),
                    property("StopIfTrue", "Boolean"),
                    property("Delete", "Sub"),
                ]
            }
        }
        AboveAverage => {
            const {
                &[
                    property("AboveBelow", "XlAboveBelow"),
                    property("NumStdDev", "Long"),
                    member("AppliesTo", Range),
                    member("Font", Font),
                    member("Interior", Interior),
                    property("StopIfTrue", "Boolean"),
                    property("Delete", "Sub"),
                ]
            }
        }
        UniqueValues => {
            const {
                &[
                    property("DupeUnique", "XlDupeUnique"),
                    member("AppliesTo", Range),
                    member("Font", Font),
                    member("Interior", Interior),
                    property("StopIfTrue", "Boolean"),
                    property("Delete", "Sub"),
                ]
            }
        }
        Databar => const { &[
            member("AppliesTo", Range),
            member("BarColor", FormatColor),
            member("MinPoint", ConditionValue),
            member("MaxPoint", ConditionValue),
            property("AxisColor", "Long"),
            property("AxisPosition", "XlDataBarAxisPosition"),
            property("BarFillType", "XlDataBarFillType"),
            property("Direction", "XlReadingOrder"),
            property("ShowValue", "Boolean"),
            property("PercentMin", "Long"),
            property("PercentMax", "Long"),
            property("Type", "XlFormatConditionType"),
            property("Priority", "Long"),
            property("SetFirstPriority", "Sub"),
            property("SetLastPriority", "Sub"),
            property("ModifyAppliesToRange", "(Range)"),
            property("Delete", "Sub"),
        ] },
        ConditionValue => const { &[
            property("Type", "XlConditionValueTypes"),
            property("Value", "Variant"),
            property("Modify", "(NewType As XlConditionValueTypes, [NewValue])"),
        ] },
        ColorScale => const { &[
            member("AppliesTo", Range),
            member("ColorScaleCriteria", ColorScaleCriteria),
            property("Type", "XlFormatConditionType"),
            property("Priority", "Long"),
            property("SetFirstPriority", "Sub"),
            property("SetLastPriority", "Sub"),
            property("ModifyAppliesToRange", "(Range)"),
            property("Delete", "Sub"),
        ] },
        ColorScaleCriteria => const { &[
            method("Item", ColorScaleCriterion, "(Index) As ColorScaleCriterion"),
            property("Count", "Long"),
        ] },
        ColorScaleCriterion => const { &[
            property("Type", "XlConditionValueTypes"),
            property("Value", "Variant"),
            member("FormatColor", FormatColor),
        ] },
        FormatColor => const { &[property("Color", "Long")] },
        FormatCondition => {
            const {
                &[
                    member("Font", Font),
                    member("Interior", Interior),
                    member("AppliesTo", Range),
                    property("Formula1", "Variant"),
                    property("Formula2", "Variant"),
                    property("Type", "Long"),
                    property("Operator", "Long"),
                    property("StopIfTrue", "Boolean"),
                    property("NumberFormat", "Variant"),
                    property("Priority", "Long"),
                    property("Modify", "(Type, [Operator], [Formula1], [Formula2])"),
                    property("ModifyAppliesToRange", "(Range)"),
                    property("Delete", "Sub"),
                ]
            }
        }
        DisplayFormat => {
            const {
                &[
                    member("Font", Font),
                    member("Interior", Interior),
                    member("Borders", Borders),
                    member("Parent", Range),
                    member("Application", Application),
                    property("Creator", "Long"),
                    property("NumberFormat", "Variant"),
                    property("HorizontalAlignment", "Variant"),
                    property("VerticalAlignment", "Variant"),
                    property("WrapText", "Variant"),
                    property("Orientation", "Variant"),
                    property("IndentLevel", "Variant"),
                    property("ShrinkToFit", "Variant"),
                    property("Locked", "Variant"),
                    property("FormulaHidden", "Variant"),
                    property("MergeCells", "Variant"),
                ]
            }
        }
        Areas => {
            const {
                &[
                    method("Item", Range, "(Index) As Range"),
                    property("Count", "Long"),
                    member("Application", Application),
                    property("Creator", "Long"),
                    member("Parent", Range),
                ]
            }
        }
        Font => {
            const {
                &[
                    property("Name", "Variant"),
                    property("Bold", "Variant"),
                    property("Italic", "Variant"),
                    property("Size", "Variant"),
                    property("Underline", "Variant"),
                    property("ThemeColor", "Variant"),
                    property("TintAndShade", "Variant"),
                    property("Strikethrough", "Variant"),
                    property("ColorIndex", "Variant"),
                    property("Color", "Variant"),
                    member("Parent", Range),
                ]
            }
        }
        Interior => {
            const {
                &[
                    property("ColorIndex", "Variant"),
                    property("Color", "Variant"),
                    property("ThemeColor", "Variant"),
                    property("TintAndShade", "Variant"),
                    member("Parent", Range),
                ]
            }
        }
        Form => {
            const {
                &[
                    member("Controls", Controls),
                    member("ActiveControl", Control),
                    property("Cycle", "fmCycle"),
                    property("Scroll", "([ActionX], [ActionY])"),
                    property("ScrollBars", "fmScrollBars"),
                    property("KeepScrollBarsVisible", "fmScrollBars"),
                    property("ScrollHeight", "Single"),
                    property("ScrollWidth", "Single"),
                    property("ScrollLeft", "Single"),
                    property("ScrollTop", "Single"),
                    property("Hide", "Sub"),
                    property("Visible", "Boolean"),
                    property("Tag", "String"),
                    property("ShowModal", "Boolean"),
                    member("Picture", Picture),
                    property("PictureSizeMode", "fmPictureSizeMode"),
                    property("PictureAlignment", "fmPictureAlignment"),
                    property("PictureTiling", "Boolean"),
                    member("Font", StdFont),
                    property("Caption", "String"),
                    property("Name", "String"),
                    property("Width", "Single"),
                    property("Height", "Single"),
                ]
            }
        }
        Frame => {
            const {
                &[
                    member("Controls", Controls),
                    member("Font", StdFont),
                    member("ActiveControl", Control),
                    property("Cycle", "fmCycle"),
                    property("Scroll", "([ActionX], [ActionY])"),
                    property("ScrollBars", "fmScrollBars"),
                    property("KeepScrollBarsVisible", "fmScrollBars"),
                    property("ScrollHeight", "Single"),
                    property("ScrollWidth", "Single"),
                    property("ScrollLeft", "Single"),
                    property("ScrollTop", "Single"),
                    property("Parent", "Object"),
                    property("Move", "([Left], [Top], [Width], [Height], [Layout])"),
                    property("Caption", "String"),
                    property("Name", "String"),
                    property("Enabled", "Boolean"),
                    property("TabIndex", "Integer"),
                    property("TabStop", "Boolean"),
                    property("Visible", "Boolean"),
                ]
            }
        }
        Picture => const { &[property("Height", "Long"), property("Type", "Integer"), property("Width", "Long")] },
        Image => {
            const {
                &[
                    property("Name", "String"),
                    property("Parent", "Object"),
                    member("Picture", Picture),
                    property("PictureSizeMode", "fmPictureSizeMode"),
                    property("PictureAlignment", "fmPictureAlignment"),
                    property("PictureTiling", "Boolean"),
                    property("AutoSize", "Boolean"),
                    property("BackColor", "Long"),
                    property("BorderColor", "Long"),
                    property("BackStyle", "fmBackStyle"),
                    property("BorderStyle", "fmBorderStyle"),
                    property("SpecialEffect", "fmSpecialEffect"),
                    property("Move", "([Left], [Top], [Width], [Height], [Layout])"),
                    property("Visible", "Boolean"),
                    property("Enabled", "Boolean"),
                ]
            }
        }
        Borders => {
            const {
                &[
                    method("Item", Border, "(Index) As Border"),
                    property("Count", "Long"),
                    property("Color", "Variant"),
                    property("ColorIndex", "Variant"),
                    property("LineStyle", "Variant"),
                    property("Weight", "Variant"),
                    property("ThemeColor", "XlThemeColor"),
                    property("TintAndShade", "Single"),
                    member("Parent", Range),
                ]
            }
        }
        Border => {
            const {
                &[
                    property("Color", "Variant"),
                    property("ColorIndex", "Variant"),
                    property("LineStyle", "Variant"),
                    property("Weight", "Variant"),
                    property("ThemeColor", "XlThemeColor"),
                    property("TintAndShade", "Single"),
                    member("Parent", Range),
                ]
            }
        }
        Comment => {
            const {
                &[
                    property("Author", "String"),
                    property("Text", "([Text], [Start], [Overwrite]) As String"),
                    property("Delete", "Sub"),
                    property("Delete", "Sub"),
                    member("Parent", Range),
                    member("Application", Application),
                    property("Creator", "Long"),
                ]
            }
        }
        Comments => {
            const {
                &[
                    method("Item", Comment, "(Index As Long) As Comment"),
                    property("Count", "Long"),
                    member("Parent", Worksheet),
                    member("Application", Application),
                    property("Creator", "Long"),
                ]
            }
        }
        CommentThreaded => {
            const {
                &[
                    property("Text", "([Text], [Start], [Overwrite]) As String"),
                    property("Delete", "Sub"),
                    method("Replies", CommentsThreaded, "([Index]) As Object"),
                    member("Author", Author),
                    property("Parent", "Object"),
                    member("Application", Application),
                    property("Creator", "Long"),
                ]
            }
        }
        CommentsThreaded => {
            const {
                &[
                    method("Item", CommentThreaded, "(Index As Long) As CommentThreaded"),
                    property("Count", "Long"),
                    property("Parent", "Object"),
                    member("Application", Application),
                    property("Creator", "Long"),
                ]
            }
        }
        Author => {
            const {
                &[
                    property("Name", "String"),
                    member("Parent", CommentThreaded),
                    member("Application", Application),
                    property("Creator", "Long"),
                ]
            }
        }
        DocumentProperties => {
            const {
                &[
                    method("Item", DocumentProperty, "(Index) As DocumentProperty"),
                    method("Add", DocumentProperty, "(Name, LinkToContent, [Type], [Value], [LinkSource]) As DocumentProperty"),
                    property("Count", "Long"),
                    member("Parent", Workbook),
                    member("Application", Application),
                ]
            }
        }
        DocumentProperty => {
            const {
                &[
                    property("Name", "String"),
                    property("Type", "MsoDocProperties"),
                    property("LinkToContent", "Boolean"),
                    property("LinkSource", "String"),
                    property("Value", "Variant"),
                    property("Delete", "Sub"),
                    member("Parent", DocumentProperties),
                    member("Application", Application),
                ]
            }
        }
        Hyperlinks => {
            const {
                &[
                    method("Item", Hyperlink, "(Index As Long) As Hyperlink"),
                    method(
                        "Add", Hyperlink,
                        "(Anchor, Address, [SubAddress], [ScreenTip], [TextToDisplay]) As Hyperlink",
                    ),
                    property("Delete", "Sub"),
                    property("Count", "Long"),
                    property("Parent", "Object"),
                    member("Application", Application),
                    property("Creator", "Long"),
                ]
            }
        }
        Hyperlink => {
            const {
                &[
                    property("Address", "String"),
                    property("SubAddress", "String"),
                    property("ScreenTip", "String"),
                    property("TextToDisplay", "String"),
                    property("Delete", "Sub"),
                    member("Range", Range),
                    member("Application", Application),
                    property("Creator", "Long"),
                ]
            }
        }
        Shapes => const { &[
            method("AddShape", Shape, "(Type As MsoAutoShapeType, Left, Top, Width, Height) As Shape"),
            method("AddTextbox", Shape, "(Orientation, Left, Top, Width, Height) As Shape"),
            method("AddLine", Shape, "(BeginX, BeginY, EndX, EndY) As Shape"),
            method("AddPicture", Shape, "(FileName, LinkToFile, SaveWithDocument, Left, Top, Width, Height) As Shape"),
            method("Item", Shape, "(Index) As Shape"),
            method("Range", ShapeRange, "(Index) As ShapeRange"),
            property("Count", "Long"),
            member("Parent", Worksheet),
        ] },
        ShapeRange => const { &[
            method("Item", Shape, "(Index) As Shape"),
            property("Count", "Long"),
            property("Left", "Single"),
            property("Top", "Single"),
            property("Width", "Single"),
            property("Height", "Single"),
            property("LockAspectRatio", "MsoTriState"),
            property("Visible", "MsoTriState"),
            property("Delete", "Sub"),
        ] },
        Shape => const { &[
            member("TopLeftCell", Range),
            member("BottomRightCell", Range),
            property("Name", "String"),
            property("AlternativeText", "String"),
            property("Title", "String"),
            property("AutoShapeType", "MsoAutoShapeType"),
            property("Type", "MsoShapeType"),
            property("ID", "Long"),
            property("Left", "Single"),
            property("Top", "Single"),
            property("Width", "Single"),
            property("Height", "Single"),
            property("LockAspectRatio", "MsoTriState"),
            property("Rotation", "Single"),
            property("Visible", "MsoTriState"),
            property("Placement", "XlPlacement"),
            property("HorizontalFlip", "MsoTriState"),
            property("VerticalFlip", "MsoTriState"),
            property("HasChart", "MsoTriState"),
            property("ZOrderPosition", "Long"),
            property("ZOrder", "(ZOrderCmd As MsoZOrderCmd)"),
            property("Flip", "(FlipCmd As MsoFlipCmd)"),
            property("Delete", "Sub"),
            member("TextFrame", TextFrame),
            member("Fill", FillFormat),
            member("Line", LineFormat),
            member("Chart", Chart),
            member("Parent", Worksheet),
        ] },
        FillFormat => const { &[
            member("ForeColor", ColorFormat),
            property("Solid", "Sub"),
            property("Type", "MsoFillType"),
            property("Transparency", "Single"),
            member("Parent", Shape),
        ] },
        LineFormat => const { &[
            member("ForeColor", ColorFormat),
            property("Weight", "Single"),
            property("DashStyle", "MsoLineDashStyle"),
            property("Transparency", "Single"),
            member("Parent", Shape),
        ] },
        ColorFormat => const { &[property("RGB", "Long")] },
        TextFrame => const { &[
            method("Characters", Characters, "([Start], [Length]) As Characters"),
            member("Parent", Shape),
        ] },
        CellCharacters => const { &[
            property("Text", "String"), property("Caption", "String"), property("Count", "Long"),
            member("Parent", Range), member("Font", Font),
            property("Insert", "(String As String) As Variant"), property("Delete", "() As Variant"),
        ] },
        Characters => const { &[
            property("Text", "String"),
            property("Caption", "String"),
            property("Count", "Long"),
            member("Parent", TextFrame),
        ] },
        PivotCaches => const { &[
            method("Create", PivotCache, "(SourceType, [SourceData], [Version]) As PivotCache"),
            method("Add", PivotCache, "(SourceType, [SourceData]) As PivotCache"),
            method("Item", PivotCache, "(Index) As PivotCache"),
            property("Count", "Long"),
            member("Parent", Workbook),
            member("Application", Application),
            property("Creator", "Long"),
        ] },
        PivotCache => const { &[
            method("CreatePivotTable", PivotTable, "(TableDestination, [TableName], [ReadData], [DefaultVersion]) As PivotTable"),
            property("SourceType", "XlPivotTableSourceType"),
            property("SourceData", "Variant"),
            property("Index", "Long"),
            member("Parent", Workbook),
            member("Application", Application),
            property("Creator", "Long"),
        ] },
        PivotTables => const { &[
            method("Item", PivotTable, "(Index) As PivotTable"),
            property("Count", "Long"),
            member("Parent", Worksheet),
            member("Application", Application),
            property("Creator", "Long"),
        ] },
        PivotLayout => const { &[
            member("Application", Application),
            member("Parent", Chart),
            member("PivotTable", PivotTable),
            method("PivotFields", PivotFields, "([Index]) As Object"),
            property("Creator", "Long"),
        ] },
        PivotTable => const { &[
            property("Name", "String"),
            member("PivotCache", PivotCache),
            member("TableRange1", Range),
            member("TableRange2", Range),
            member("DataBodyRange", Range),
            method("PivotFields", PivotFields, "([Index]) As Object"),
            method("DataFields", PivotFields, "([Index]) As Object"),
            method("AddDataField", PivotField, "(Field, [Caption], [Function]) As PivotField"),
            property("RefreshTable", "() As Boolean"),
            method("GetPivotData", Range, "([DataField], [Field1], [Item1], …) As Range"),
            member("Parent", Worksheet),
            member("Application", Application),
            property("Creator", "Long"),
        ] },
        PivotFields => const { &[
            method("Item", PivotField, "(Index) As PivotField"),
            property("Count", "Long"),
            member("Parent", PivotTable),
            member("Application", Application),
            property("Creator", "Long"),
        ] },
        PivotField => const { &[
            property("Name", "String"),
            property("Caption", "String"),
            property("SourceName", "String"),
            property("Orientation", "XlPivotFieldOrientation"),
            property("ShowDetail", "Boolean"),
            property("Function", "XlConsolidationFunction"),
            property("Position", "Long"),
            method("PivotItems", PivotItems, "([Index]) As Object"),
            member("Parent", PivotTable),
            member("Application", Application),
            property("Creator", "Long"),
        ] },
        PivotItems => const { &[
            method("Item", PivotItem, "(Index) As PivotItem"),
            property("Count", "Long"),
            member("Parent", PivotField),
            member("Application", Application),
            property("Creator", "Long"),
        ] },
        PivotItem => const { &[
            property("Name", "String"),
            property("Caption", "String"),
            property("SourceName", "String"),
            property("Value", "String"),
            property("Visible", "Boolean"),
            property("ShowDetail", "Boolean"),
            property("Position", "Long"),
            member("Parent", PivotField),
            member("Application", Application),
            property("Creator", "Long"),
        ] },
        ListObjects => {
            const {
                &[
                    method("Item", ListObject, "(Index) As ListObject"),
                    method(
                        "Add", ListObject,
                        "([SourceType], Source As Range, [LinkSource], XlListObjectHasHeaders, [Destination], [TableStyleName]) As ListObject",
                    ),
                    property("Count", "Long"),
                    member("Parent", Worksheet),
                    member("Application", Application),
                    property("Creator", "Long"),
                ]
            }
        }
        ListObject => {
            const {
                &[
                    property("Name", "String"),
                    property("DisplayName", "String"),
                    member("Range", Range),
                    member("HeaderRowRange", Range),
                    member("DataBodyRange", Range),
                    member("TotalsRowRange", Range),
                    member("AutoFilter", AutoFilter),
                    member("Sort", Sort),
                    method("ListColumns", ListColumns, "([Index]) As Object"),
                    method("ListRows", ListRows, "([Index]) As Object"),
                    property("Unlist", "Sub"),
                    property("Resize", "(Range As Range)"),
                    property("ShowHeaders", "Boolean"),
                    property("ShowTotals", "Boolean"),
                    property("ShowTableStyleFirstColumn", "Boolean"),
                    property("ShowTableStyleLastColumn", "Boolean"),
                    property("ShowTableStyleRowStripes", "Boolean"),
                    property("ShowTableStyleColumnStripes", "Boolean"),
                    member("Parent", Worksheet),
                    member("Application", Application),
                    property("Creator", "Long"),
                ]
            }
        }
        ListColumns | ListRows => {
            const COLUMNS: &[Member] = &[
                method("Item", ListColumn, "(Index) As ListColumn"),
                method("Add", ListColumn, "([Position]) As ListColumn"),
                property("Count", "Long"),
                member("Parent", ListObject),
                member("Application", Application),
                property("Creator", "Long"),
            ];
            const ROWS: &[Member] = &[
                method("Item", ListRow, "(Index) As ListRow"),
                method("Add", ListRow, "([Position], [AlwaysInsert]) As ListRow"),
                property("Count", "Long"),
                member("Parent", ListObject),
                member("Application", Application),
                property("Creator", "Long"),
            ];
            if kind == ListColumns {
                COLUMNS
            } else {
                ROWS
            }
        }
        ListColumn => {
            const {
                &[
                    property("Name", "String"),
                    property("Index", "Long"),
                    property("Delete", "Sub"),
                    member("Range", Range),
                    member("DataBodyRange", Range),
                    member("Total", Range),
                    property("TotalsCalculation", "XlTotalsCalculation"),
                    member("Parent", ListObject),
                    member("Application", Application),
                    property("Creator", "Long"),
                ]
            }
        }
        ListRow => {
            const {
                &[
                    property("Index", "Long"),
                    property("Delete", "Sub"),
                    member("Range", Range),
                    member("Parent", ListObject),
                    member("Application", Application),
                    property("Creator", "Long"),
                ]
            }
        }
        Validation => {
            const {
                &[
                    property(
                        "Add",
                        "(Type, [AlertStyle], [Operator], [Formula1], [Formula2])",
                    ),
                    property(
                        "Modify",
                        "([Type], [AlertStyle], [Operator], [Formula1], [Formula2])",
                    ),
                    property("Delete", "Sub"),
                    property("IgnoreBlank", "Boolean"),
                    property("InCellDropdown", "Boolean"),
                    property("ShowInput", "Boolean"),
                    property("ShowError", "Boolean"),
                    property("InputTitle", "String"),
                    property("InputMessage", "String"),
                    property("ErrorTitle", "String"),
                    property("ErrorMessage", "String"),
                    property("Value", "Boolean"),
                    property("Type", "Long"),
                    property("Operator", "Long"),
                    property("AlertStyle", "Long"),
                    property("Formula1", "String"),
                    property("Formula2", "String"),
                    member("Parent", Range),
                ]
            }
        }
        Controls => {
            const {
                &[
                    member("Item", Control),
                    property("Count", "Long"),
                    property("Parent", "Object"),
                    property("Move", "(X, Y)"),
                    method("Add", Control, "(ProgID, [Name], [Visible]) As Control"),
                    property("Remove", "(CollectionIndex)"),
                    property("Clear", "Sub"),
                ]
            }
        }
        TextBox => {
            const {
                &[
                    member("Font", StdFont),
                    property("ControlSource", "String"),
                    property("Name", "String"),
                    property("Parent", "Object"),
                    property("Text", "String"),
                    property("Value", "String"),
                    property("Enabled", "Boolean"),
                    property("TabIndex", "Integer"),
                    property("TabStop", "Boolean"),
                    property("Visible", "Boolean"),
                ]
            }
        }
        ListBox | ComboBox => {
            const {
                &[
                    member("Font", StdFont),
                    property("Name", "String"),
                    property("Parent", "Object"),
                    property("Enabled", "Boolean"),
                    property("TabIndex", "Integer"),
                    property("TabStop", "Boolean"),
                    property("Visible", "Boolean"),
                    property("AddItem", "([Item], [VarIndex])"),
                    property("RemoveItem", "(Index)"),
                    property("Clear", "Sub"),
                    property("ListIndex", "Long"),
                    property("ListCount", "Long"),
                    property("List", "([Row], [Column]) As Variant"),
                    property("Column", "([Column], [Row]) As Variant"),
                    property("ColumnCount", "Long"),
                    property("ColumnWidths", "String"),
                    property("ColumnHeads", "Boolean"),
                    property("BoundColumn", "Integer"),
                    property("TextColumn", "Integer"),
                    property("MatchEntry", "fmMatchEntry"),
                    property("RowSource", "String"),
                    property("Text", "String"),
                    property("Value", "Variant"),
                ]
            }
        }
        TabStrip => {
            const {
                &[
                    property("Name", "String"),
                    property("Parent", "Object"),
                    property("Value", "Long"),
                    property("Count", "Long"),
                    member("Tabs", Tabs),
                    member("SelectedItem", Tab),
                    member("Font", StdFont),
                    property("TabOrientation", "fmTabOrientation"),
                    property("Style", "fmTabStyle"),
                    property("MultiRow", "Boolean"),
                    property("TabFixedWidth", "Single"),
                    property("TabFixedHeight", "Single"),
                    method("Add", Tab, "([Name], [Caption], [Index]) As Tab"),
                    property("Remove", "(CollectionIndex)"),
                    property("Clear", "Sub"),
                    property("Visible", "Boolean"),
                    property("Enabled", "Boolean"),
                    property("TabIndex", "Integer"),
                    property("TabStop", "Boolean"),
                ]
            }
        }
        Tabs => {
            const {
                &[
                    method("Item", Tab, "(CollectionIndex) As Tab"),
                    member("Parent", TabStrip),
                    member("SelectedItem", Tab),
                    property("Count", "Long"),
                    method("Add", Tab, "([Name], [Caption], [Index]) As Tab"),
                    property("Remove", "(CollectionIndex)"),
                    property("Clear", "Sub"),
                ]
            }
        }
        MultiPage => {
            const {
                &[
                    property("Name", "String"),
                    property("Parent", "Object"),
                    property("Value", "Long"),
                    property("Count", "Long"),
                    member("Pages", Pages),
                    member("SelectedItem", Page),
                    member("Font", StdFont),
                    property("TabOrientation", "fmTabOrientation"),
                    property("Style", "fmTabStyle"),
                    property("MultiRow", "Boolean"),
                    property("TabFixedWidth", "Single"),
                    property("TabFixedHeight", "Single"),
                    method("Add", Page, "([Name], [Caption], [Index]) As Page"),
                    property("Remove", "(CollectionIndex)"),
                    property("Clear", "Sub"),
                    property("Enabled", "Boolean"),
                    property("TabIndex", "Integer"),
                    property("TabStop", "Boolean"),
                    property("Visible", "Boolean"),
                ]
            }
        }
        Pages => {
            const {
                &[
                    method("Item", Page, "(CollectionIndex) As Page"),
                    member("Parent", MultiPage),
                    member("SelectedItem", Page),
                    property("Count", "Long"),
                    method("Add", Page, "([Name], [Caption], [Index]) As Page"),
                    property("Remove", "(CollectionIndex)"),
                    property("Clear", "Sub"),
                ]
            }
        }
        Page => {
            const {
                &[
                    member("Controls", Controls),
                    member("ActiveControl", Control),
                    property("Cycle", "fmCycle"),
                    property("Scroll", "([ActionX], [ActionY])"),
                    property("ScrollBars", "fmScrollBars"),
                    property("KeepScrollBarsVisible", "fmScrollBars"),
                    property("ScrollHeight", "Single"),
                    property("ScrollWidth", "Single"),
                    property("ScrollLeft", "Single"),
                    property("ScrollTop", "Single"),
                    member("Parent", MultiPage),
                    property("Name", "String"),
                    property("Index", "Integer"),
                    property("Caption", "String"),
                    property("ControlTipText", "String"),
                    property("Accelerator", "String"),
                    property("Tag", "String"),
                    property("TransitionEffect", "fmTransitionEffect"),
                    property("TransitionPeriod", "Long"),
                    property("Enabled", "Boolean"),
                    property("Visible", "Boolean"),
                ]
            }
        }
        Tab => {
            const {
                &[
                    property("Name", "String"),
                    member("Parent", TabStrip),
                    property("Index", "Integer"),
                    property("Caption", "String"),
                    property("ControlTipText", "String"),
                    property("Tag", "String"),
                    property("Accelerator", "String"),
                    property("Enabled", "Boolean"),
                    property("Visible", "Boolean"),
                ]
            }
        }
        Toggle => {
            const {
                &[
                    property("ControlSource", "String"),
                    property("Name", "String"),
                    member("Picture", Picture),
                property("PicturePosition", "fmPicturePosition"),
                member("Font", StdFont),
                    property("Parent", "Object"),
                    property("Accelerator", "String"),
                    property("Caption", "String"),
                    property("Value", "Variant"),
                    property("TripleState", "Boolean"),
                    property("Enabled", "Boolean"),
                    property("TabIndex", "Integer"),
                    property("TabStop", "Boolean"),
                    property("Visible", "Boolean"),
                ]
            }
        }
        SpinButton | ScrollBar => {
            const NUMERIC_CONTROL_MEMBERS: &[Member] = &[
                property("ControlSource", "String"),
                property("Name", "String"),
                property("Parent", "Object"),
                property("Enabled", "Boolean"),
                property("TabIndex", "Integer"),
                property("TabStop", "Boolean"),
                property("Visible", "Boolean"),
                property("Value", "Long"),
                property("Min", "Long"),
                property("Max", "Long"),
                property("SmallChange", "Long"),
                property("Orientation", "Long"),
                property("Delay", "Long"),
                property("LargeChange", "Long"),
            ];
            if kind == SpinButton {
                &NUMERIC_CONTROL_MEMBERS[..NUMERIC_CONTROL_MEMBERS.len() - 1]
            } else {
                NUMERIC_CONTROL_MEMBERS
            }
        }
        CommandButton | Label | Control => {
            const CONTROL_MEMBERS: &[Member] = &[
                property("Name", "String"),
                property("Caption", "String"),
                property("Enabled", "Boolean"),
                property("Visible", "Boolean"),
                property("Parent", "Object"),
                member("Picture", Picture),
                property("PicturePosition", "fmPicturePosition"),
                member("Font", StdFont),
                property("WordWrap", "Boolean"),
                property("Accelerator", "String"),
                property("TabIndex", "Integer"),
                property("TabStop", "Boolean"),
                property("Default", "Boolean"),
                property("Cancel", "Boolean"),
                property("TakeFocusOnClick", "Boolean"),
            ];
            match kind {
                CommandButton => CONTROL_MEMBERS,
                Label => &CONTROL_MEMBERS[..10],
                _ => &CONTROL_MEMBERS[..5],
            }
        }
        Collection => {
            const {
                &[
                    property("Add", "(Item, [Key], [Before], [After])"),
                    property("Item", "(Index) As Variant"),
                    property("Remove", "(Index)"),
                    property("Count", "Long"),
                ]
            }
        }
        Dictionary => {
            const {
                &[
                    property("Add", "Add(Key, Item)"),
                    property("Exists", "Exists(Key) As Boolean"),
                    property("Item", "Item(Key) As Variant"),
                    property("Remove", "Remove(Key)"),
                    property("RemoveAll", "Sub"),
                    property("Count", "Long"),
                    property("CompareMode", "Long"),
                    property("Items", "Items() As Variant"),
                    property("Keys", "Keys() As Variant"),
                    property("Key", "Key(Key) As Variant"),
                ]
            }
        }
        RegExp => const { &[
            property("Pattern", "String"),
            property("Global", "Boolean"),
            property("IgnoreCase", "Boolean"),
            property("MultiLine", "Boolean"),
            property("PasswordChar", "String"),
            collection_method("Execute", RegExpMatches, "(SourceString As String) As MatchCollection"),
            property("Replace", "(SourceString As String, ReplaceVar As Variant) As String"),
            property("Test", "(SourceString As String) As Boolean"),
        ] },
        RegExpMatches => const { &[
            property("Count", "Long"),
            method("Item", RegExpMatch, "(Index As Long) As Match"),
        ] },
        RegExpMatch => const { &[
            property("FirstIndex", "Long"),
            property("Length", "Long"),
            property("Value", "String"),
            member("SubMatches", RegExpSubMatches),
        ] },
        RegExpSubMatches => const { &[
            property("Count", "Long"),
            property("Item", "(Index As Long) As String"),
        ] },
    }
}

fn declared_kind(name: &str) -> Option<Kind> {
    if name.eq_ignore_ascii_case("excel.tab") {
        return Some(Kind::WorksheetTab);
    }
    let name = name.rsplit('.').next()?.to_ascii_lowercase();
    Some(match name.as_str() {
        "application" => Kind::Application,
        "worksheetfunction" => Kind::WorksheetFunction,
        "workbook" => Kind::Workbook,
        "workbooks" => Kind::Workbooks,
        "addins" => Kind::AddIns,
        "addin" => Kind::AddIn,
        "sheets" => Kind::Sheets,
        "window" => Kind::Window,
        "windows" => Kind::Windows,
        "worksheets" => Kind::Worksheets,
        "worksheet" => Kind::Worksheet,
        "pagesetup" => Kind::PageSetup,
        "outline" => Kind::Outline,
        "graphic" => Kind::Graphic,
        "protection" => Kind::WorksheetProtection,
        "alloweditranges" => Kind::AllowEditRanges,
        "alloweditrange" => Kind::AllowEditRange,
        "autofilter" => Kind::AutoFilter,
        "filters" => Kind::Filters,
        "filter" => Kind::Filter,
        "sort" => Kind::Sort,
        "sortfields" => Kind::SortFields,
        "sortfield" => Kind::SortField,
        "sortonvalue" => Kind::SortOnValue,
        "chartobjects" => Kind::ChartObjects,
        "chartobject" => Kind::ChartObject,
        "chart" => Kind::Chart,
        "charttitle" => Kind::ChartTitle,
        "datatable" => Kind::DataTable,
        "legend" => Kind::Legend,
        "seriescollection" => Kind::SeriesCollection,
        "chartgroups" => Kind::ChartGroups,
        "chartgroup" => Kind::ChartGroup,
        "series" => Kind::Series,
        "datalabels" => Kind::DataLabels,
        "datalabel" => Kind::DataLabel,
        "points" => Kind::Points,
        "point" => Kind::Point,
        "chartformat" => Kind::ChartFormat,
        "axes" => Kind::Axes,
        "axis" => Kind::Axis,
        "axistitle" => Kind::AxisTitle,
        "gridlines" => Kind::Gridlines,
        "ticklabels" => Kind::TickLabels,
        "chartarea" => Kind::ChartArea,
        "plotarea" => Kind::PlotArea,
        "names" => Kind::Names,
        "name" => Kind::Name,
        "range" => Kind::Range,
        "displayformat" => Kind::DisplayFormat,
        "formatconditions" => Kind::FormatConditions,
        "databar" => Kind::Databar,
        "conditionvalue" => Kind::ConditionValue,
        "colorscale" => Kind::ColorScale,
        "colorscalecriteria" => Kind::ColorScaleCriteria,
        "colorscalecriterion" => Kind::ColorScaleCriterion,
        "iconsetcondition" => Kind::IconSetCondition,
        "iconsets" => Kind::IconSets,
        "iconset" => Kind::IconSet,
        "iconcriteria" => Kind::IconCriteria,
        "iconcriterion" => Kind::IconCriterion,
        "icon" => Kind::Icon,
        "formatcolor" => Kind::FormatColor,
        "formatcondition" => Kind::FormatCondition,
        "top10" => Kind::Top10,
        "aboveaverage" => Kind::AboveAverage,
        "uniquevalues" => Kind::UniqueValues,
        "areas" => Kind::Areas,
        "font" => Kind::Font,
        "interior" => Kind::Interior,
        "borders" => Kind::Borders,
        "border" => Kind::Border,
        "validation" => Kind::Validation,
        "comment" => Kind::Comment,
        "comments" => Kind::Comments,
        "commentthreaded" => Kind::CommentThreaded,
        "commentsthreaded" => Kind::CommentsThreaded,
        "author" => Kind::Author,
        "hyperlinks" => Kind::Hyperlinks,
        "documentproperties" => Kind::DocumentProperties,
        "documentproperty" => Kind::DocumentProperty,
        "hyperlink" => Kind::Hyperlink,
        "shapes" => Kind::Shapes,
        "shape" => Kind::Shape,
        "shaperange" => Kind::ShapeRange,
        "textframe" => Kind::TextFrame,
        "characters" => Kind::Characters,
        "fillformat" => Kind::FillFormat,
        "lineformat" => Kind::LineFormat,
        "colorformat" => Kind::ColorFormat,
        "pivotcaches" => Kind::PivotCaches,
        "pivotcache" => Kind::PivotCache,
        "pivottables" => Kind::PivotTables,
        "pivottable" => Kind::PivotTable,
        "pivotlayout" => Kind::PivotLayout,
        "pivotfields" => Kind::PivotFields,
        "pivotfield" => Kind::PivotField,
        "pivotitems" => Kind::PivotItems,
        "pivotitem" => Kind::PivotItem,
        "listobjects" => Kind::ListObjects,
        "listobject" => Kind::ListObject,
        "listcolumns" => Kind::ListColumns,
        "listcolumn" => Kind::ListColumn,
        "listrows" => Kind::ListRows,
        "listrow" => Kind::ListRow,
        "userform" => Kind::Form,
        "frame" => Kind::Frame,
        "image" => Kind::Image,
        "picture" | "stdpicture" | "ipicturedisp" => Kind::Picture,
        "controls" => Kind::Controls,
        "textbox" => Kind::TextBox,
        "listbox" => Kind::ListBox,
        "combobox" => Kind::ComboBox,
        "tabstrip" => Kind::TabStrip,
        "tabs" => Kind::Tabs,
        "tab" => Kind::Tab,
        "multipage" => Kind::MultiPage,
        "pages" => Kind::Pages,
        "page" => Kind::Page,
        "checkbox" | "togglebutton" | "optionbutton" => Kind::Toggle,
        "spinbutton" => Kind::SpinButton,
        "scrollbar" => Kind::ScrollBar,
        "returnboolean" => Kind::ReturnBoolean,
        "returninteger" => Kind::ReturnInteger,
        "returnsingle" => Kind::ReturnSingle,
        "commandbutton" => Kind::CommandButton,
        "label" => Kind::Label,
        "collection" => Kind::Collection,
        "dictionary" => Kind::Dictionary,
        "stdfont" => Kind::StdFont,
        "filesystemobject" => Kind::FileSystemObject,
        "file" => Kind::File,
        "folder" => Kind::Folder,
        "files" => Kind::Files,
        "folders" => Kind::Folders,
        "textstream" => Kind::TextStream,
        "filedialog" => Kind::FileDialog,
        "filedialogfilters" => Kind::FileDialogFilters,
        "filedialogfilter" => Kind::FileDialogFilter,
        "filedialogselecteditems" => Kind::FileDialogSelectedItems,
        "regexp" => Kind::RegExp,
        "matchcollection" => Kind::RegExpMatches,
        "match" => Kind::RegExpMatch,
        "submatches" => Kind::RegExpSubMatches,
        _ => return None,
    })
}

#[derive(Clone, Default)]
struct ModuleContext {
    module_name: Option<String>,
    me: Option<Kind>,
    current_class: Option<String>,
    current_form: Option<String>,
    controls: BTreeMap<String, (String, Kind)>,
    form_control_keys: BTreeSet<String>,
    sql_tables: super::embedded_sql::TableSchema,
    active_sheet_tables: std::sync::Arc<super::embedded_sql::TableSchema>,
    project: std::sync::Arc<[ProjectDefinitions]>,
    references: std::sync::Arc<[CatalogType]>,
    automation: std::sync::Arc<[ibis_vba::AutomationClass]>,
}

#[derive(Default)]
pub(crate) struct EditorCompletions {
    context: RefCell<ModuleContext>,
    paused_hover: RefCell<Weak<RefCell<PausedHover>>>,
    reference_bindings: RefCell<super::references::ReferenceBindings>,
    workbook_sql_schema: RefCell<super::embedded_sql::TableSchema>,
    external_sql_schema: RefCell<super::embedded_sql::TableSchema>,
}

#[derive(Default)]
pub(crate) struct PausedHover {
    pub visible: bool,
    frame: Option<HoverFrame>,
}

struct HoverFrame {
    module: Option<String>,
    source: ropey::Rope,
    procedure: Range<usize>,
    values: BTreeMap<String, String>,
}

impl PausedHover {
    pub(crate) fn clear(&mut self) {
        self.frame = None;
    }

    pub(crate) fn remember(
        &mut self,
        module: Option<&str>,
        source: &ropey::Rope,
        stop: usize,
        locals: &[ibis_vba::TraceLocal],
    ) {
        self.frame = procedure_body_at(&source.to_string(), stop).map(|procedure| HoverFrame {
            module: module.map(str::to_lowercase),
            source: source.clone(),
            procedure,
            values: locals.iter().map(|local| (local.name.to_lowercase(), local.value.clone())).collect(),
        });
    }

    fn value(
        &self,
        rope: &ropey::Rope,
        offset: usize,
        module: Option<&str>,
    ) -> Option<lsp_types::Hover> {
        let frame = self.frame.as_ref().filter(|_| self.visible)?;
        if module != frame.module.as_deref()
            || !frame.procedure.contains(&offset)
            || rope != &frame.source
        {
            return None;
        }
        let source = rope.to_string();
        let lookup = definition_use(&source, offset)?;
        if lookup.receiver.is_some() || lookup.type_name || !lookup.origin.contains(&offset) {
            return None;
        }
        let spelling = &source[lookup.origin.clone()];
        let value = frame.values.get(&lookup.name)?;
        Some(vba_hover(rope, &lookup.origin, &format!("{spelling} = {value}")))
    }
}

#[derive(Clone)]
struct ProjectDefinitions {
    module: usize,
    name: String,
    spelling: String,
    kind: ModuleKind,
    document: Option<Kind>,
    source: ropey::Rope,
    public: BTreeMap<String, Symbol>,
    property_writers: PropertyWriters,
    controls: BTreeMap<String, (String, Kind)>,
    records: BTreeMap<String, RecordDeclaration>,
    enumerations: BTreeMap<String, EnumDeclaration>,
}

impl EditorCompletions {
    pub(crate) fn bind_debug_hover(&self, hover: &Rc<RefCell<PausedHover>>) {
        *self.paused_hover.borrow_mut() = Rc::downgrade(hover);
    }

    pub(super) fn reference_bindings(&self) -> super::references::ReferenceBindings {
        self.reference_bindings.borrow().clone()
    }

    pub(super) fn set_automation_classes(&self, classes: &[ibis_vba::AutomationClass]) {
        self.context.borrow_mut().automation = classes.into();
    }

    pub(super) fn set_reference_types(&self, mut types: Vec<CatalogType>) {
        types.sort_by_key(|catalog| catalog.priority);
        let mut context = self.context.borrow_mut();
        context.references = types.into();
        *self.reference_bindings.borrow_mut() = reference_binding_snapshot(&context);
    }

    #[cfg(test)]
    pub(super) fn add_reference_type(&self, catalog: CatalogType) {
        self.add_reference_types(std::iter::once(catalog));
    }

    pub(super) fn add_reference_types(&self, catalogs: impl IntoIterator<Item = CatalogType>) {
        let mut context = self.context.borrow_mut();
        let mut types = context.references.to_vec();
        for catalog in catalogs {
            if let Some(previous) = types.iter_mut().find(|previous| {
                previous.priority == catalog.priority
                    && previous.name.eq_ignore_ascii_case(&catalog.name)
            }) {
                *previous = catalog;
            } else {
                types.push(catalog);
            }
        }
        types.sort_by_key(|catalog| catalog.priority);
        context.references = types.into();
        *self.reference_bindings.borrow_mut() = reference_binding_snapshot(&context);
    }

    pub(crate) fn set_workbook_schema(
        &self,
        presentation: &ibis_doc_model::Presentation,
        active: ibis_doc_model::SlideId,
    ) {
        self.set_active_sheet_tables(presentation, active);
        *self.workbook_sql_schema.borrow_mut() = super::embedded_sql::workbook_table_schema(presentation);
        self.refresh_sql_schema();
    }

    pub(crate) fn set_active_sheet_tables(
        &self,
        presentation: &ibis_doc_model::Presentation,
        active: ibis_doc_model::SlideId,
    ) {
        let mut tables = super::embedded_sql::TableSchema::new();
        if let Some(sheet) = presentation.slide(active)
            .and_then(ibis_doc_model::sheet_calc::sheet_of_slide)
        {
            for table in &sheet.tables {
                let name = table.object_name();
                tables.insert(name.to_lowercase(), (name.to_owned(), table.columns.clone()));
            }
        }
        self.context.borrow_mut().active_sheet_tables = tables.into();
    }

    pub(super) fn set_external_sql_schema(&self, tables: super::embedded_sql::TableSchema) {
        *self.external_sql_schema.borrow_mut() = tables;
        self.refresh_sql_schema();
    }

    pub(super) fn has_external_sql_schema(&self) -> bool {
        !self.external_sql_schema.borrow().is_empty()
    }

    fn refresh_sql_schema(&self) {
        let mut tables = self.external_sql_schema.borrow().clone();
        let mut context = self.context.borrow_mut();
        tables.extend(self.workbook_sql_schema.borrow().iter().map(|(name, table)| (name.clone(), table.clone())));
        context.sql_tables = tables;
    }

    pub(super) fn set_project(&self, modules: &[Module], current: usize, workbook: Option<usize>) {
        self.context.borrow_mut().project = modules
            .iter()
            .enumerate()
            .filter(|(index, module)| {
                *index != current && matches!(module.kind,
                    ModuleKind::Standard | ModuleKind::Class | ModuleKind::Form | ModuleKind::Document)
            })
            .map(|(module, definition)| {
                let source = super::module_source(definition);
                let declarations = symbols(source, 0);
                let public = declarations
                    .procedures
                    .into_iter()
                    .chain(declarations.globals)
                    .filter(|(_, symbol)| symbol.public)
                    .collect();
                ProjectDefinitions {
                    module,
                    name: definition.name.to_lowercase(),
                    spelling: definition.name.clone(),
                    kind: definition.kind,
                    document: (definition.kind == ModuleKind::Document).then_some(
                        if Some(module) == workbook { Kind::Workbook } else { Kind::Worksheet },
                    ),
                    source: ropey::Rope::from_str(source),
                    public,
                    property_writers: PropertyWriters(declarations.property_writers.0
                        .into_iter().filter(|(_, symbol)| symbol.public).collect()),
                    controls: form_controls(definition).map(|(_, name, kind)| (name.to_lowercase(), (name, kind))).collect(),
                    records: declarations.records,
                    enumerations: declarations.enumerations,
                }
            })
            .collect();
    }

    pub(super) fn set_module(&self, module: &Module, workbook: bool) {
        let mut context = ModuleContext {
            module_name: Some(module.name.to_lowercase()),
            me: match module.kind {
                ModuleKind::Document if workbook => Some(Kind::Workbook),
                ModuleKind::Document => Some(Kind::Worksheet),
                ModuleKind::Form => Some(Kind::Form),
                _ => None,
            },
            current_class: (module.kind == ModuleKind::Class).then(|| module.name.clone()),
            current_form: (module.kind == ModuleKind::Form).then(|| module.name.clone()),
            ..Default::default()
        };
        for (top_level, name, kind) in form_controls(module) {
            let key = name.to_lowercase();
            if top_level {
                context.form_control_keys.insert(key.clone());
            }
            context.controls.insert(key, (name, kind));
        }
        let mut old = self.context.borrow_mut();
        context.sql_tables = std::mem::take(&mut old.sql_tables);
        context.active_sheet_tables = old.active_sheet_tables.clone();
        context.project = std::mem::take(&mut old.project);
        context.references = std::mem::take(&mut old.references);
        context.automation = std::mem::take(&mut old.automation);
        *old = context;
    }
}

fn control_completion_kind(control: ControlKind) -> Kind {
    match control {
        ControlKind::Frame => Kind::Frame,
        ControlKind::Image => Kind::Image,
        ControlKind::Button(_) => Kind::CommandButton,
        ControlKind::Label => Kind::Label,
        ControlKind::TextBox => Kind::TextBox,
        ControlKind::RefEdit => Kind::RefEdit,
        ControlKind::ListBox => Kind::ListBox,
        ControlKind::ComboBox { .. } => Kind::ComboBox,
        ControlKind::TabStrip => Kind::TabStrip,
        ControlKind::MultiPage => Kind::MultiPage,
        ControlKind::Page => Kind::Page,
        ControlKind::CheckBox
        | ControlKind::OptionButton
        | ControlKind::ToggleButton => Kind::Toggle,
        ControlKind::Numeric(settings) if settings.large_change.is_some() => {
            Kind::ScrollBar
        }
        ControlKind::Numeric(_) => Kind::SpinButton,
    }
}

fn form_controls(module: &Module) -> impl Iterator<Item = (bool, String, Kind)> {
    module.design.as_ref().and_then(|design| design.as_ref().ok())
        .and_then(|design| design.instantiate(&module.name, module.form_objects.as_deref().unwrap_or_default()).ok())
        .into_iter().flat_map(|form| form.controls)
        .filter(|control| control.kind != ControlKind::Page)
        .map(|control| {
            let kind = control_completion_kind(control.kind);
            (control.parent.is_none(), control.name, kind)
        })
}

fn project_form_controls<'a>(
    context: &'a ModuleContext, name: &str,
) -> Option<&'a BTreeMap<String, (String, Kind)>> {
    if context.current_form.as_deref().is_some_and(|form| form.eq_ignore_ascii_case(name)) {
        return Some(&context.controls);
    }
    context.project.iter()
        .find(|module| module.kind == ModuleKind::Form && module.name == name)
        .map(|module| &module.controls)
}

fn word<'a>(token: &Token<'a>) -> Option<&'a str> {
    match token.kind {
        TokenKind::Word(name) => Some(name),
        _ => None,
    }
}

fn is_word(token: &Token<'_>, name: &str) -> bool {
    word(token).is_some_and(|word| word.eq_ignore_ascii_case(name))
}

#[derive(Clone)]
enum ReceiverType {
    Array(Box<ReceiverType>),
    Host(Kind),
    Class(String),
    Record(String),
    Registered(CatalogReturn),
    Me,
}

#[derive(Clone)]
struct Symbol {
    name: String,
    kind: Option<ReceiverType>,
    range: Range<usize>,
    public: bool,
    external: bool,
    property: bool,
}

impl Symbol {
    fn from_token(
        token: &Token<'_>,
        line_start: usize,
        kind: Option<ReceiverType>,
    ) -> Option<Self> {
        Some(Self {
            name: word(token)?.into(),
            kind,
            range: line_start + token.range.start..line_start + token.range.end,
            public: false,
            external: false,
            property: false,
        })
    }
}

#[derive(Default)]
struct Symbols {
    module_constants: FormConstants,
    globals: BTreeMap<String, Symbol>,
    procedures: BTreeMap<String, Symbol>,
    property_writers: PropertyWriters,
    locals: BTreeMap<String, Symbol>,
    records: BTreeMap<String, RecordDeclaration>,
    enumerations: BTreeMap<String, EnumDeclaration>,
    active_sub: Option<String>,
    procedure_body: Option<Range<usize>>,
}

#[derive(Clone, Copy, Eq, Ord, PartialEq, PartialOrd)]
enum PropertyWrite {
    Let,
    Set,
}

#[derive(Clone, Default)]
struct PropertyWriters(BTreeMap<(String, PropertyWrite), Symbol>);

impl PropertyWriters {
    fn definition<'a>(
        &'a self,
        name: &str,
        write: Option<PropertyWrite>,
        read: Option<&'a Symbol>,
    ) -> Option<&'a Symbol> {
        match write {
            Some(write) => self.0.get(&(name.to_owned(), write))
                .or_else(|| read.filter(|symbol| !symbol.property)),
            None => read,
        }
    }
}

#[derive(Clone)]
struct RecordDeclaration {
    symbol: Symbol,
    fields: BTreeMap<String, Symbol>,
}

#[derive(Clone)]
struct EnumDeclaration {
    symbol: Symbol,
    members: BTreeMap<String, Symbol>,
}

impl Symbols {
    fn declaration(&self, name: &str) -> Option<&Symbol> {
        self.locals.get(name).or_else(|| self.globals.get(name))
    }
}

pub(crate) fn procedure_outline(source: &str) -> Vec<(String, usize)> {
    let mut procedures: Vec<_> = symbols(source, source.len())
        .procedures
        .into_values()
        .filter(|procedure| !procedure.external)
        .map(|procedure| (procedure.name, procedure.range.start))
        .collect();
    procedures.sort_unstable_by_key(|entry| entry.1);
    procedures
}

pub(super) fn callable_procedures(source: &str) -> Vec<(String, usize, bool)> {
    symbols(source, source.len()).procedures.into_iter()
        .filter(|(_, symbol)| !symbol.external && !symbol.property)
        .map(|(key, symbol)| (key, symbol.range.start, symbol.public))
        .collect()
}

pub(crate) fn sub_at_offset(source: &str, offset: usize) -> Option<String> {
    symbols(source, offset).active_sub
}

pub(super) fn procedure_body_at(source: &str, cursor: usize) -> Option<Range<usize>> {
    symbols(source, cursor).procedure_body
}

/// Resolve class names for direct receiver calls in one procedure. Keep
/// untyped names too, since they shadow a same-named default form instance.
pub(super) fn procedure_receivers(
    source: &str,
    cursor: usize,
) -> Option<(Range<usize>, BTreeMap<String, Option<String>>, FormConstants)> {
    let mut scope = symbols(source, cursor);
    for key in scope.locals.keys() {
        scope.module_constants.names.remove(key);
        scope.module_constants.modes.remove(key);
        scope.module_constants.integers.remove(key);
    }
    scope.module_constants.vba_shadowed = scope.locals.contains_key("vba")
        || scope.globals.contains_key("vba") || scope.procedures.contains_key("vba");
    scope.module_constants.hide_intrinsics(scope.locals.keys().chain(scope.globals.keys()).chain(scope.procedures.keys()));
    let bindings = scope.globals.into_iter().chain(scope.locals).map(|(key, symbol)| {
        let class = match symbol.kind {
            Some(ReceiverType::Class(name)) => Some(name),
            _ => None,
        };
        (key, class)
    }).collect();
    Some((scope.procedure_body?, bindings, scope.module_constants))
}

fn kind_after_as(tokens: &[&Token<'_>], index: usize) -> Option<ReceiverType> {
    let first = index
        + 1
        + usize::from(
            tokens
                .get(index + 1)
                .is_some_and(|token| is_word(token, "New")),
        );
    let qualified = tokens
        .get(first + 1)
        .is_some_and(|token| token.kind == TokenKind::Punctuation('.'));
    let name = word(tokens.get(first)?)?;
    let name = if qualified {
        format!("{name}.{}", word(tokens.get(first + 2)?)?)
    } else {
        name.to_owned()
    };
    Some(ReceiverType::Class(name.to_lowercase()))
}

fn procedure_return_kind(tokens: &[&Token<'_>], name_index: usize) -> Option<ReceiverType> {
    let mut depth = 0usize;
    for (index, token) in tokens.iter().enumerate().skip(name_index + 1) {
        match token.kind {
            TokenKind::Punctuation('(') => depth += 1,
            TokenKind::Punctuation(')') => depth = depth.checked_sub(1)?,
            _ if depth == 0 && is_word(token, "As") => return kind_after_as(tokens, index),
            _ => {}
        }
    }
    None
}

fn declaration_name<'a, 'src>(
    before_as: &[&'a Token<'src>],
) -> Option<(&'a Token<'src>, bool)> {
    let (&last, rest) = before_as.split_last()?;
    if last.kind != TokenKind::Punctuation(')') {
        return Some((last, false));
    }
    let mut depth = 1;
    for (index, token) in rest.iter().enumerate().rev() {
        match token.kind {
            TokenKind::Punctuation(')') => depth += 1,
            TokenKind::Punctuation('(') => {
                depth -= 1;
                if depth == 0 {
                    return Some((*rest.get(index.checked_sub(1)?)?, true));
                }
            }
            _ => {}
        }
    }
    None
}

fn parameter_tokens<'a, 'src>(tokens: &'a [&'a Token<'src>]) -> &'a [&'a Token<'src>] {
    let Some(open) = tokens.iter().position(|token| token.kind == TokenKind::Punctuation('(')) else {
        return &[];
    };
    let parameters = &tokens[open + 1..];
    let mut depth = 0usize;
    for (index, token) in parameters.iter().enumerate() {
        match token.kind {
            TokenKind::Punctuation('(') => depth += 1,
            TokenKind::Punctuation(')') if depth == 0 => return &parameters[..index],
            TokenKind::Punctuation(')') => depth -= 1,
            _ => {}
        }
    }
    parameters
}

fn variable_declarators<'a, 'src>(
    tokens: &'a [&'a Token<'src>],
) -> impl Iterator<Item = &'a [&'a Token<'src>]> {
    let mut depth = 0usize;
    tokens.split(move |token| match token.kind {
        TokenKind::Punctuation('(') => {
            depth += 1;
            false
        }
        TokenKind::Punctuation(')') => {
            depth = depth.saturating_sub(1);
            false
        }
        TokenKind::Punctuation(',') => depth == 0,
        _ => false,
    })
}

fn continues_on_next_line(line: &str) -> bool {
    line.trim_end().ends_with('_')
        && line.ends_with(super::VBA_LINE_BREAKS)
        && tokenize(line).is_ok_and(|tokens| {
            tokens.iter().all(|token| token.kind != TokenKind::EndLine)
        })
}

fn logical_lines(source: &str) -> impl Iterator<Item = (usize, &str)> {
    let mut offset = 0;
    let mut lines = super::physical_lines(source);
    std::iter::from_fn(move || {
        let mut line = lines.next()?;
        let start = offset;
        offset += line.len();
        while continues_on_next_line(line) {
            let Some(next) = lines.next() else { break };
            line = next;
            offset += line.len();
        }
        Some((start, &source[start..offset]))
    })
}

fn logical_line_at(source: &str, offset: usize) -> Option<(usize, &str)> {
    source.get(..offset)?;
    logical_lines(source).find(|(start, line)| {
        let end = start + line.len();
        offset < end || offset == end && end == source.len() && (
            !line.ends_with(super::VBA_LINE_BREAKS)
                || super::physical_lines(line).last().is_some_and(continues_on_next_line)
        )
    }).or(Some((offset, "")))
}

// Infer only a literal ProgID on a straight-line Set assignment. Never resolve
// registry entries or instantiate a COM object while inspecting an editor draft.
fn literal_automation_kind(tokens: &[&Token<'_>]) -> Option<Kind> {
    let [function, open, argument, close] = tokens else { return None };
    if !is_word(function, "CreateObject")
        || open.kind != TokenKind::Punctuation('(')
        || close.kind != TokenKind::Punctuation(')')
    {
        return None;
    }
    let TokenKind::Text(id) = &argument.kind else { return None };
    let id = id.to_ascii_lowercase();
    Some(match id.as_str() {
        "scripting.dictionary" => Kind::Dictionary,
        "scripting.filesystemobject" => Kind::FileSystemObject,
        "vbscript.regexp" | "vbscript.regexp.55" => Kind::RegExp,
        "msxml2.domdocument.6.0" => Kind::DOMDocument60,
        _ => {
            let class = id.strip_prefix("adodb.")?;
            match class.strip_suffix(".2.8").or_else(|| class.strip_suffix(".6.0")).unwrap_or(class) {
                "stream" => Kind::Stream,
                "connection" => Kind::Connection,
                "command" => Kind::Command,
                "recordset" => Kind::Recordset,
                "parameter" => Kind::Parameter,
                _ => return None,
            }
        }
    })
}

fn assigned_object_kind(
    rhs: &[&Token<'_>],
    inferred: &BTreeMap<String, Kind>,
    locals: &BTreeMap<String, Symbol>,
    me: Option<Kind>,
) -> Option<Kind> {
    let (root, tail) = rhs.split_first()?;
    let key = word(root)?.to_lowercase();
    let (mut kind, mut rest) = if let Some(created) = rhs.get(..4).and_then(literal_automation_kind) {
        (created, &rhs[4..])
    } else {
        let declared = locals.get(&key).and_then(|symbol| symbol.kind.as_ref());
        let kind = match declared {
            None if key == "me" => me?,
            None if key == "controls" && me == Some(Kind::Form) => Kind::Controls,
            Some(ReceiverType::Class(name)) if name.starts_with("msforms.") => declared_kind(name)?,
            Some(ReceiverType::Class(name)) if name.starts_with("excel.") => declared_kind(name)?,
            None => *inferred.get(&key)?,
            Some(ReceiverType::Class(name)) if name == "object" || name == "variant" => *inferred.get(&key)?,
            _ => return None,
        };
        (kind, tail)
    };
    while let [dot, field, tail @ ..] = rest {
        if dot.kind != TokenKind::Punctuation('.') {
            return None;
        }
        let name = word(field)?;
        let entry = members(kind).iter().find(|member| member.name.eq_ignore_ascii_case(name))?;
        kind = if kind == Kind::Controls && name.eq_ignore_ascii_case("Add")
            && let [open, id, separator, ..] = tail
            && open.kind == TokenKind::Punctuation('(')
            && matches!(separator.kind, TokenKind::Punctuation(',' | ')'))
            && let TokenKind::Text(prog_id) = &id.kind
        {
            control_completion_kind(ControlKind::creation_spec(prog_id)?.0)
        } else {
            entry.result?
        };
        rest = tail;
        if rest.first().is_some_and(|token| token.kind == TokenKind::Punctuation('(')) {
            let mut depth = 0usize;
            let end = rest.iter().position(|token| {
                match token.kind {
                    TokenKind::Punctuation('(') => depth += 1,
                    TokenKind::Punctuation(')') => depth -= 1,
                    _ => {}
                }
                depth == 0
            })?;
            rest = &rest[end + 1..];
            if !entry.returns_collection {
                kind = indexed_kind(kind);
            }
        }
    }
    rest.is_empty().then_some(kind)
}

// Keep constant substitution local to a procedure. Reading arbitrary
// expressions here would execute user code while the editor is typing.
#[derive(Clone, Default)]
pub(super) struct FormConstants {
    vba_shadowed: bool,
    hidden_intrinsics: BTreeSet<String>,
    names: BTreeMap<String, String>,
    modes: BTreeMap<String, bool>,
    integers: BTreeMap<String, i32>,
    assigned_integers: BTreeMap<String, i32>,
    locals: BTreeMap<String, bool>,
    short_integers: BTreeSet<String>,
    assigned: BTreeMap<String, String>,
    assigned_modes: BTreeMap<String, bool>,
}

enum FormScalar {
    Text(String),
    Integer(i32),
}

impl FormScalar {
    fn into_text(self) -> String {
        match self {
            Self::Text(s) => s,
            Self::Integer(n) => n.to_string(),
        }
    }

    fn combine(self, op: &str, rhs: Self) -> Option<Self> {
        if op == "&" || (op == "+" && matches!((&self, &rhs), (Self::Text(_), Self::Text(_)))) {
            let mut text = self.into_text();
            let suffix = rhs.into_text();
            if text.len() + suffix.len() > 512 { return None; }
            text.push_str(&suffix);
            return Some(Self::Text(text));
        }
        let (Self::Integer(a), Self::Integer(b)) = (self, rhs) else { return None };
        let result = match op {
            "+" => a.checked_add(b)?,
            "-" => a.checked_sub(b)?,
            "*" => a.checked_mul(b)?,
            _ => return None,
        };
        // Integer overflow can depend on the inferred subtype. Never
        // route a modal call based on an ambiguous promotion.
        i16::try_from(result).ok().map(|n| Self::Integer(i32::from(n)))
    }
}

impl FormConstants {
    pub(super) fn hide_intrinsics<'a>(&mut self, names: impl Iterator<Item = &'a String>) {
        for name in names {
            let key = name.trim_end_matches('$').to_ascii_lowercase();
            if matches!(key.as_str(), "mid" | "left" | "right" | "trim" | "ltrim" | "rtrim" | "cstr") {
                self.hidden_intrinsics.insert(key);
            }
        }
    }

    pub(super) fn record(&mut self, statement: &[TokenKind<'_>]) {
        use TokenKind::{Operator, Punctuation, Text, Word};
        let [Word(first), declarations @ ..] = statement else { return };
        if !first.eq_ignore_ascii_case("Const") { return }
        for item in declarations.split(|token| matches!(token, Punctuation(','))) {
            let expression = match item {
                [Word(name), Operator("="), expr @ ..] => Some((name, None, expr)),
                [Word(name), Word(keyword), Word(ty), Operator("="), expr @ ..]
                    if keyword.eq_ignore_ascii_case("As") => Some((name, Some(ty), expr)),
                _ => None,
            };
            if let Some((name, ty, expr)) = expression && expr.len() > 1 {
                let key = name.to_lowercase();
                match self.scalar(expr) {
                    Some(FormScalar::Text(value)) if ty.is_none_or(|t|
                        t.eq_ignore_ascii_case("String") || t.eq_ignore_ascii_case("Variant")) => {
                        self.names.insert(key, value);
                    }
                    Some(FormScalar::Integer(number)) if Self::fits_declaration(item, number) => {
                        self.integers.insert(key.clone(), number);
                        if matches!(number, 0 | 1) { self.modes.insert(key, number == 1); }
                    }
                    _ => {}
                }
                continue;
            }
            let (name, value) = match item {
                [Word(name), Operator("="), value] => (name, value),
                [Word(name), Word(keyword), Word(ty), Operator("="), value]
                    if keyword.eq_ignore_ascii_case("As")
                        && ["String", "Integer", "Long", "Variant"].iter().any(|t| ty.eq_ignore_ascii_case(t)) => (name, value),
                _ => continue,
            };
            let key = name.to_lowercase();
            if let Some(number) = self.integer(value)
                && Self::fits_declaration(item, number)
            {
                self.integers.insert(key.clone(), number);
                if matches!(number, 0 | 1) {
                    self.modes.insert(key, number == 1);
                }
                continue;
            }
            match value {
                Text(text) if text.len() <= 512 => { self.names.insert(key, text.to_string()); }
                Word(word) => {
                    let source = word.to_lowercase();
                    if let Some(value) = self.names.get(&source).cloned() {
                        self.names.insert(key, value);
                    } else if let Some(mode) = self.modal(word) {
                        self.modes.insert(key, mode);
                    }
                }
                _ => {}
            }
        }
    }

    fn fits_declaration(item: &[TokenKind<'_>], number: i32) -> bool {
        use TokenKind::{Operator, Word};
        match item {
            [_, _, Word(ty), Operator("="), ..] if ty.eq_ignore_ascii_case("Integer") => i16::try_from(number).is_ok(),
            [_, _, Word(ty), Operator("="), ..] => ty.eq_ignore_ascii_case("Long") || ty.eq_ignore_ascii_case("Variant"),
            _ => true,
        }
    }

    fn integer(&self, token: &TokenKind<'_>) -> Option<i32> {
        match token {
            TokenKind::Number(_) => token.integer_literal(),
            TokenKind::Word(name) => {
                let key = name.to_lowercase();
                self.integers.get(&key).or_else(|| self.assigned_integers.get(&key)).copied()
            }
            _ => None,
        }
    }

    // Track only explicitly typed procedure locals. A call can change a
    // ByRef argument, so discard mutable facts at unknown statements.
    pub(super) fn advance(&mut self, statement: &[TokenKind<'_>]) {
        use TokenKind::{Number, Operator, Punctuation, Word};
        let statement = match statement {
            [] => return,
            [Word(w), ..] if w.eq_ignore_ascii_case("Const") => return,
            [Word(w), rest @ ..] if w.eq_ignore_ascii_case("Dim") => {
                for declaration in rest.split(|token| matches!(token, Punctuation(','))) {
                    if let [Word(name), Word(as_word), Word(ty)] = declaration
                        && as_word.eq_ignore_ascii_case("As")
                        && ["String", "Integer", "Long"].iter().any(|t| ty.eq_ignore_ascii_case(t))
                    {
                        self.locals.insert(name.to_lowercase(), ty.eq_ignore_ascii_case("String"));
                        if ty.eq_ignore_ascii_case("Integer") {
                            self.short_integers.insert(name.to_lowercase());
                        }
                    }
                }
                return;
            }
            [Word(w), rest @ ..] if w.eq_ignore_ascii_case("Let") => rest,
            rest => rest,
        };
        if let [Word(name), Operator("="), expr @ ..] = statement {
            let key = name.to_lowercase();
            match self.locals.get(&key) {
                Some(true) => {
                    if let Some(text) = self.constant_text(expr) {
                        self.assigned.insert(key, text);
                        return;
                    }
                }
                Some(false) => {
                    if let Some(FormScalar::Integer(n)) = self.scalar(expr)
                        && (!self.short_integers.contains(&key) || i16::try_from(n).is_ok())
                    {
                        self.assigned_integers.insert(key.clone(), n);
                        self.assigned_modes.remove(&key);
                        if matches!(n, 0 | 1) {
                            self.assigned_modes.insert(key, n == 1);
                        }
                        return;
                    }
                    let mode = match expr {
                        [Number("0")] => Some(false),
                        [Number("1")] => Some(true),
                        [Word(word)] => self.modal(word),
                        _ => None,
                    };
                    if let Some(mode) = mode {
                        self.assigned_integers.insert(key.clone(), i32::from(mode));
                        self.assigned_modes.insert(key, mode);
                        return;
                    }
                }
                None => {}
            }
        }
        self.assigned.clear();
        self.assigned_modes.clear();
        self.assigned_integers.clear();
    }

    pub(super) fn modal(&self, word: &str) -> Option<bool> {
        match word.to_lowercase().as_str() {
            "vbmodal" => Some(true),
            "vbmodeless" => Some(false),
            key => self.modes.get(key).or_else(|| self.assigned_modes.get(key)).copied(),
        }
    }

    pub(super) fn literal<'a>(&'a self, arg: &'a TokenKind<'_>) -> Option<&'a str> {
        match arg {
            TokenKind::Text(name) => Some(name),
            TokenKind::Word(name) => {
                let key = name.to_lowercase();
                self.names.get(&key).or_else(|| self.assigned.get(&key)).map(String::as_str)
            }
            _ => None,
        }
    }

    // Evaluate only literals and previously proven local facts. A call,
    // unresolved name or incomplete expression invalidates the entire result.
    fn scalar(&self, tokens: &[TokenKind<'_>]) -> Option<FormScalar> {
        let mut rest = tokens;
        let value = self.scalar_part(&mut rest, 0, 0)?;
        rest.is_empty().then_some(value)
    }

    fn scalar_part(&self, rest: &mut &[TokenKind<'_>], minimum: u8, depth: u8) -> Option<FormScalar> {
        use TokenKind::{Operator, Punctuation};
        if depth > 32 { return None; }
        let (first, tail) = rest.split_first()?;
        *rest = tail;
        let mut value = match first {
            TokenKind::Word(word) if (word.eq_ignore_ascii_case("VBA") && !self.vba_shadowed)
                || matches!(rest.first(), Some(Punctuation('('))) => {
                let function = match *rest {
                    [Punctuation('.'), TokenKind::Word(name), Punctuation('('), tail @ ..] => {
                        *rest = tail;
                        name
                    }
                    [Punctuation('('), tail @ ..] if !self.hidden_intrinsics.contains(
                        &word.trim_end_matches('$').to_ascii_lowercase()
                    ) => {
                        *rest = tail;
                        word
                    }
                    _ => return None,
                };
                let arg = self.scalar_part(rest, 0, depth + 1)?;
                let text = arg.into_text();
                let result = match function.to_ascii_lowercase().as_str() {
                    "cstr" => text,
                    "trim" | "trim$" => text.trim_matches(' ').to_owned(),
                    "ltrim" | "ltrim$" => text.trim_start_matches(' ').to_owned(),
                    "rtrim" | "rtrim$" => text.trim_end_matches(' ').to_owned(),
                    "mid" | "mid$" => {
                        let index = |rest: &mut &[TokenKind<'_>]| {
                            let [Punctuation(','), tail @ ..] = *rest else { return None };
                            *rest = tail;
                            let FormScalar::Integer(n) = self.scalar_part(rest, 0, depth + 1)? else { return None };
                            usize::try_from(n).ok()
                        };
                        let start = index(rest)?.checked_sub(1)?;
                        let units = text.encode_utf16().collect::<Vec<_>>();
                        let part = units.get(start..).unwrap_or_default();
                        let len = if matches!(rest.first(), Some(Punctuation(','))) {
                            index(rest)?.min(part.len())
                        } else {
                            part.len()
                        };
                        String::from_utf16(&part[..len]).ok()?
                    }
                    "left" | "left$" | "right" | "right$" => {
                        let [Punctuation(','), tail @ ..] = *rest else { return None };
                        *rest = tail;
                        let FormScalar::Integer(n) = self.scalar_part(rest, 0, depth + 1)? else { return None };
                        let units = text.encode_utf16().collect::<Vec<_>>();
                        let n = usize::try_from(n).ok()?.min(units.len());
                        let part = if function.to_ascii_lowercase().starts_with("left") {
                            &units[..n]
                        } else {
                            &units[units.len() - n..]
                        };
                        String::from_utf16(part).ok()?
                    }
                    _ => return None,
                };
                let [Punctuation(')'), tail @ ..] = *rest else { return None };
                *rest = tail;
                FormScalar::Text(result)
            }
            Punctuation('(') => {
                let nested = self.scalar_part(rest, 0, depth + 1)?;
                let [Punctuation(')'), tail @ ..] = *rest else { return None };
                *rest = tail;
                nested
            }
            token => match self.integer(token) {
                Some(n) => FormScalar::Integer(n),
                None => {
                    let text = self.literal(token)?;
                    if text.len() > 512 { return None; }
                    FormScalar::Text(text.to_owned())
                }
            }
        };
        while let [Operator(op), tail @ ..] = *rest {
            let precedence = match *op {
                "&" => 1,
                "+" | "-" => 2,
                "*" => 3,
                _ => return None,
            };
            if precedence < minimum { break; }
            *rest = tail;
            let rhs = self.scalar_part(rest, precedence + 1, depth + 1)?;
            value = value.combine(op, rhs)?;
        }
        Some(value)
    }

    pub(super) fn is_one(&self, tokens: &[TokenKind<'_>]) -> bool {
        matches!(self.scalar(tokens), Some(FormScalar::Integer(1)))
    }

    pub(super) fn constant_text(&self, tokens: &[TokenKind<'_>]) -> Option<String> {
        match self.scalar(tokens)? {
            FormScalar::Text(value) => Some(value),
            FormScalar::Integer(_) => None,
        }
    }

    pub(super) fn added_form(&self, tokens: &[TokenKind<'_>]) -> Option<String> {
        use TokenKind::{Punctuation, Word};
        let [Word(collection), Punctuation('.'), Word(add), Punctuation('('), args @ .., Punctuation(')')] = tokens else { return None };
        if !collection.eq_ignore_ascii_case("UserForms") || !add.eq_ignore_ascii_case("Add") {
            return None;
        }
        let args = match args {
            [Word(key), TokenKind::Operator(":="), value @ ..] if key.eq_ignore_ascii_case("name") => value,
            _ => args,
        };
        self.constant_text(args)
    }
}

// Only propagate straight-line assignments. Neither editor completion nor
// the modal runner should guess which side of a branch was taken.
pub(super) fn track_new_receiver(
    inferred: &mut BTreeMap<String, String>, statement: &[TokenKind<'_>],
    user_forms_shadowed: bool, constants: &FormConstants, declared: impl Fn(&str) -> Option<String>,
) {
    use TokenKind::{Operator, Punctuation, Word};
    let Some(Word(first)) = statement.first() else { return };
    if ["If", "ElseIf", "Else", "End", "Select", "Case", "For", "Next",
        "Do", "Loop", "While", "Wend", "GoTo", "GoSub", "Resume", "Return"]
        .iter().any(|keyword| first.eq_ignore_ascii_case(keyword))
    {
        inferred.clear();
        return;
    }
    let [Word(set), Word(variable), Operator("="), rhs @ ..] = statement else { return };
    if !set.eq_ignore_ascii_case("Set") { return }
    let class = match rhs {
        [Word(new), Word(name)] if new.eq_ignore_ascii_case("New") => Some(name.to_lowercase()),
        [Word(new), Word(owner), Punctuation('.'), Word(name)] if new.eq_ignore_ascii_case("New") =>
            Some(format!("{owner}.{name}").to_lowercase()),
        [Word(name)] | [Punctuation('('), Word(name), Punctuation(')')] => {
            let key = name.to_lowercase();
            declared(&key).filter(|ty| ty != "object" && ty != "variant")
                .or_else(|| inferred.get(&key).cloned())
        }
        _ if !user_forms_shadowed => constants.added_form(rhs).map(|name| name.to_lowercase()),
        _ => None,
    };
    let key = variable.to_lowercase();
    if let Some(class) = class {
        inferred.insert(key, class);
    } else {
        inferred.remove(&key);
    }
}

fn symbols(source: &str, cursor: usize) -> Symbols {
    project_symbols(source, cursor, &[], None)
}

fn project_symbols(source: &str, cursor: usize, project: &[ProjectDefinitions], me: Option<Kind>) -> Symbols {
    let mut result = Symbols::default();
    for module in project.iter().filter(|module| module.kind == ModuleKind::Standard) {
        result.module_constants.hide_intrinsics(module.public.keys());
    }
    let mut inferred = BTreeMap::new();
    let mut constructed = BTreeMap::new();
    let mut constants = FormConstants::default();
    let mut procedure: Option<(usize, Option<String>)> = None;
    let mut locals = BTreeMap::new();
    let mut record: Option<RecordDeclaration> = None;
    let mut enumeration: Option<EnumDeclaration> = None;
    for (start, line) in logical_lines(source) {
        let Ok(tokens) = tokenize(line) else { continue };
        let count = tokens
            .iter()
            .position(|token| matches!(token.kind, TokenKind::EndLine | TokenKind::EndFile))
            .unwrap_or(tokens.len());
        let tokens = &tokens[..count];
        let label = ibis_vba::line_label_prefix(tokens);
        let tokens: Vec<_> = tokens[label..].iter().collect();
        for tokens in tokens.split(|token| token.kind == TokenKind::Punctuation(':')) {
            let Some(first) = tokens.first() else {
                continue;
            };
            if procedure.is_some() && start + first.range.start < cursor {
                if label > 0 {
                    constructed.clear();
                    constants.assigned.clear();
                    constants.assigned_modes.clear();
                } else if is_word(first, "Set") || is_word(first, "Const") || is_word(first, "Dim")
                    || !constants.locals.is_empty() || !constructed.is_empty() {
                    let statement: Vec<_> = tokens.iter().map(|t| t.kind.clone()).collect();
                    let shadowed = locals.contains_key("userforms")
                        || result.globals.contains_key("userforms") || result.procedures.contains_key("userforms");
                    constants.vba_shadowed = locals.contains_key("vba") || result.globals.contains_key("vba")
                        || result.procedures.contains_key("vba");
                    for pair in statement.windows(2) {
                        if let [TokenKind::Word(name), TokenKind::Punctuation('(')] = pair {
                            let key = name.trim_end_matches('$').to_ascii_lowercase();
                            if locals.contains_key(&key) || result.globals.contains_key(&key)
                                || result.procedures.contains_key(&key)
                            {
                                constants.hide_intrinsics(std::iter::once(&key));
                            }
                        }
                    }
                    constants.record(&statement);
                    track_new_receiver(&mut constructed, &statement, shadowed, &constants, |key| {
                        let Some(symbol) = locals.get(key).or_else(|| result.globals.get(key)) else {
                            // The default form instance is implicit only when unshadowed.
                            return project.iter().find(|module| module.kind == ModuleKind::Form
                                && module.name == key && !result.procedures.contains_key(key))
                                .map(|module| module.name.clone());
                        };
                        match &symbol.kind {
                            Some(ReceiverType::Class(ty)) => Some(ty.clone()),
                            _ => None,
                        }
                    });
                    constants.advance(&statement);
                }
                if label > 0 || ["If", "ElseIf", "Else", "End", "Select", "Case", "For", "Next",
                    "Do", "Loop", "While", "Wend", "GoTo", "GoSub", "Resume", "Return"]
                    .iter().any(|keyword| is_word(first, keyword))
                {
                    inferred.clear();
                } else if let [set, variable, equals, rhs @ ..] = tokens
                    && is_word(set, "Set") && equals.kind == TokenKind::Operator("=")
                    && let Some(variable) = word(variable)
                {
                    let key = variable.to_lowercase();
                    if let Some(kind) = assigned_object_kind(rhs, &inferred, &locals, me) {
                        inferred.insert(key, kind);
                    } else {
                        inferred.remove(&key);
                    }
                }
            }
            let mut head = 0;
            while tokens.get(head).is_some_and(|token| {
                ["Public", "Private", "Friend", "Static", "Global"]
                    .iter()
                    .any(|name| is_word(token, name))
            }) {
                head += 1;
            }
            let declaration = tokens.get(head);
            let private = tokens[..head]
                .iter()
                .any(|token| is_word(token, "Private") || is_word(token, "Friend"));
            let public_field = tokens[..head]
                .iter()
                .any(|token| is_word(token, "Public") || is_word(token, "Global"));
            if let Some(current) = &mut record {
                if is_word(first, "End") && tokens.get(1).is_some_and(|token| is_word(token, "Type")) {
                    let current = record.take().expect("open Type declaration");
                    result.records.insert(current.symbol.name.to_lowercase(), current);
                } else if let Some(index) = tokens.iter().enumerate().skip(1).find_map(|(index, token)| is_word(token, "As").then_some(index))
                    && let Some((name, array)) = declaration_name(&tokens[..index])
                {
                    let kind = kind_after_as(tokens, index).map(|kind| if array { ReceiverType::Array(Box::new(kind)) } else { kind });
                    if let Some(field) = Symbol::from_token(name, start, kind) {
                        current.fields.insert(field.name.to_lowercase(), field);
                    }
                }
                continue;
            }
            if procedure.is_none() && declaration.is_some_and(|token| is_word(token, "Type")) {
                if let Some(mut symbol) = tokens.get(head + 1).and_then(|token| Symbol::from_token(token, start, None)) {
                    symbol.public = !private;
                    record = Some(RecordDeclaration { symbol, fields: BTreeMap::new() });
                }
                continue;
            }
            if let Some(current) = &mut enumeration {
                if is_word(first, "End") && tokens.get(1).is_some_and(|token| is_word(token, "Enum")) {
                    let current = enumeration.take().expect("open Enum declaration");
                    result.enumerations.insert(current.symbol.name.to_lowercase(), current);
                } else if (tokens.len() == 1 || tokens[1].kind == TokenKind::Operator("="))
                    && let Some(member) = Symbol::from_token(first, start, None)
                {
                    current.members.insert(member.name.to_lowercase(), member);
                }
                continue;
            }
            if procedure.is_none() && declaration.is_some_and(|token| is_word(token, "Enum")) {
                if let Some(mut symbol) = tokens.get(head + 1).and_then(|token| Symbol::from_token(token, start, None)) {
                    symbol.public = !private;
                    enumeration = Some(EnumDeclaration { symbol, members: BTreeMap::new() });
                }
                continue;
            }
            let external = procedure.is_none() && declaration.is_some_and(|token| is_word(token, "Declare"));
            if external {
                head += 1;
                if tokens.get(head).is_some_and(|token| is_word(token, "PtrSafe")) {
                    head += 1;
                }
            }
            let declaration = tokens.get(head);
            let is_procedure = declaration.is_some_and(|token| {
                ["Sub", "Function", "Property"]
                    .iter()
                    .any(|name| is_word(token, name))
            });
            if is_procedure {
                let property = declaration.is_some_and(|token| is_word(token, "Property"));
                let name_index = head
                    + if property {
                        2
                    } else {
                        1
                    };
                let getter = declaration.is_some_and(|token| is_word(token, "Function"))
                    || property
                        && tokens
                            .get(head + 1)
                            .is_some_and(|token| is_word(token, "Get"));
                let kind = getter
                    .then(|| procedure_return_kind(tokens, name_index))
                    .flatten();
                if let Some(mut symbol) = tokens
                    .get(name_index)
                    .and_then(|token| Symbol::from_token(token, start, kind))
                {
                    symbol.public = !private;
                    symbol.external = external;
                    symbol.property = property;
                    let sub = declaration
                        .filter(|token| is_word(token, "Sub"))
                        .map(|_| symbol.name.clone());
                    let key = symbol.name.to_lowercase();
                    if property && let Some(accessor) = tokens.get(head + 1).and_then(|token| word(token)) {
                        let write = if accessor.eq_ignore_ascii_case("Let") {
                            Some(PropertyWrite::Let)
                        } else if accessor.eq_ignore_ascii_case("Set") {
                            Some(PropertyWrite::Set)
                        } else {
                            None
                        };
                        if let Some(write) = write {
                            result.property_writers.0.insert((key.clone(), write), symbol.clone());
                        }
                    }
                    if getter || !result.procedures.contains_key(&key) {
                        result.procedures.insert(key, symbol);
                    }
                    if external {
                        continue;
                    }
                    procedure = Some((start + first.range.start, sub));
                    if start + first.range.start < cursor {
                        inferred.clear();
                        constructed.clear();
                        constants = result.module_constants.clone();
                    }
                    locals.clear();
                }
            }
            if tokens.first().is_some_and(|token| is_word(token, "End"))
                && tokens.get(1).is_some_and(|token| {
                    ["Sub", "Function", "Property"]
                        .iter()
                        .any(|name| is_word(token, name))
                })
            {
                let statement_end = start + tokens.last().unwrap().range.end;
                if let Some((begin, sub)) = procedure.take()
                    && (begin..=statement_end).contains(&cursor)
                {
                    result.locals = std::mem::take(&mut locals);
                    result.active_sub = sub;
                    result.procedure_body = Some(begin..statement_end);
                }
                continue;
            }
            let dim = declaration.is_some_and(|token| is_word(token, "Dim"));
            let constant = declaration.is_some_and(|token| is_word(token, "Const"));
            if procedure.is_none() && constant {
                let declaration = tokens[head..].iter().map(|t| t.kind.clone()).collect::<Vec<_>>();
                result.module_constants.record(&declaration);
            }
            if head == 0 && !is_procedure && !dim && !constant {
                continue;
            }
            let target = if procedure.is_some() {
                &mut locals
            } else {
                &mut result.globals
            };
            let variables = if is_procedure {
                parameter_tokens(tokens)
            } else {
                &tokens[head + usize::from(dim || constant)..]
            };
            for variable in variable_declarators(variables) {
                let Some(&name) = variable.iter().find(|token| {
                    !["WithEvents", "ByRef", "ByVal", "ParamArray", "Optional"]
                        .iter().any(|modifier| is_word(token, modifier))
                }) else { continue };
                let kind = variable.iter().position(|token| is_word(token, "As"))
                    .and_then(|index| {
                        let (declared_name, array) = declaration_name(&variable[..index])?;
                        if declared_name.range != name.range {
                            return None;
                        }
                        kind_after_as(variable, index).map(|kind| {
                            if array { ReceiverType::Array(Box::new(kind)) } else { kind }
                        })
                    });
                if let Some(mut symbol) = Symbol::from_token(name, start, kind) {
                    if procedure.is_some() && !constant && start + first.range.start < cursor {
                        let key = symbol.name.to_lowercase();
                        constants.names.remove(&key);
                        constants.modes.remove(&key);
                        constants.integers.remove(&key);
                    }
                    symbol.public = public_field;
                    if symbol.kind.is_some() {
                        target.insert(symbol.name.to_lowercase(), symbol);
                    } else {
                        target.entry(symbol.name.to_lowercase()).or_insert(symbol);
                    }
                }
            }
        }
    }
    if let Some((begin, sub)) = procedure
        && (begin..=source.len()).contains(&cursor)
    {
        result.locals = locals;
        result.active_sub = sub;
        result.procedure_body = Some(begin..source.len());
    }
    for (name, class) in constructed {
        if let Some(local) = result.locals.get_mut(&name)
            && (local.kind.is_none() || matches!(&local.kind, Some(ReceiverType::Class(ty))
                if ty == "object" || ty == "variant"))
        {
            local.kind = Some(ReceiverType::Class(class));
        }
    }
    if !result.procedures.contains_key("createobject") && result.declaration("createobject").is_none() {
        for (name, kind) in inferred {
            if let Some(local) = result.locals.get_mut(&name)
                && (local.kind.is_none() || matches!(&local.kind, Some(ReceiverType::Class(ty))
                    if ty == "object" || ty == "variant"))
            {
                local.kind = Some(ReceiverType::Host(kind));
            }
        }
    }
    result
}

struct Receiver<'a> {
    with: bool,
    members: Vec<(&'a str, bool)>,
    bang: Option<usize>,
}

#[derive(Clone, Copy)]
enum FormKeyOwner {
    Form,
    Controls,
}

fn form_key_owner(
    members: &[(&str, bool)],
    with: bool,
    outer: Option<&WithReceiver>,
) -> Option<FormKeyOwner> {
    let (owner, remaining) = if with {
        (outer?.form_key_owner?, members)
    } else {
        let [(name, false), remaining @ ..] = members else {
            return None;
        };
        if !name.eq_ignore_ascii_case("Me") {
            return None;
        }
        (FormKeyOwner::Form, remaining)
    };
    match (owner, remaining) {
        (owner, []) => Some(owner),
        (FormKeyOwner::Form, [(name, false)]) if name.eq_ignore_ascii_case("Controls") => {
            Some(FormKeyOwner::Controls)
        }
        _ => None,
    }
}

impl<'a> Receiver<'a> {
    fn explicit_name(&self) -> Option<&'a str> {
        match self.members.as_slice() {
            [(name, false)] if !self.with && self.bang.is_none() => Some(name),
            _ => None,
        }
    }

    fn before_member(tokens: &[Token<'a>], separator: usize) -> Option<Self> {
        if implicit_member(tokens, separator) {
            return Some(Self {
                with: true,
                members: Vec::new(),
                bang: None,
            });
        }
        receiver_chain(tokens)
    }

    fn resolve(
        &self,
        prefix: &str,
        symbols: &Symbols,
        context: &ModuleContext,
    ) -> Option<ReceiverType> {
        let outer = if self.with {
            Some(with_receiver(prefix, symbols, context)?)
        } else {
            None
        };
        self.resolve_scoped(outer.as_ref(), symbols, context)
    }

    fn resolve_scoped(
        &self,
        outer: Option<&WithReceiver>,
        symbols: &Symbols,
        context: &ModuleContext,
    ) -> Option<ReceiverType> {
        if let Some(bang) = self.bang {
            let (name, indexed) = self.members[bang];
            if context.me != Some(Kind::Form) || indexed {
                return None;
            }
            form_key_owner(&self.members[..bang], self.with, outer)?;
            let name = name
                .strip_prefix('[')
                .and_then(|name| name.strip_suffix(']'))
                .unwrap_or(name)
                .to_lowercase();
            if !context.form_control_keys.contains(&name) {
                return None;
            }
            let (_, kind) = context.controls.get(&name)?;
            return member_path(
                &self.members[bang + 1..],
                ReceiverType::Host(*kind),
                context,
                symbols,
            );
        }
        if self.with {
            member_path(&self.members, outer?.kind.clone(), context, symbols)
        } else {
            receiver_type(&self.members, symbols, context)
        }
    }
}

fn implicit_member(tokens: &[Token<'_>], separator: usize) -> bool {
    let Some(previous) = tokens.last() else {
        return true;
    };
    match previous.kind {
        TokenKind::Word(name) => {
            previous.range.end < separator
                && [
                    "Print", "Set", "Let", "If", "ElseIf", "Then", "Else", "With", "Call", "Not",
                    "TypeOf", "Is", "Like", "Mod", "And", "Or", "Xor", "Eqv", "Imp", "While",
                    "Until", "Case", "In", "To", "Step",
                ]
                .iter()
                .any(|keyword| name.eq_ignore_ascii_case(keyword))
        }
        TokenKind::Punctuation(')') => false,
        _ => true,
    }
}

fn receiver_chain<'a>(tokens: &[Token<'a>]) -> Option<Receiver<'a>> {
    let mut end = tokens.len();
    let mut segments = Vec::new();
    let mut bang = None;
    let with = loop {
        let mut called = false;
        if end > 0 && tokens[end - 1].kind == TokenKind::Punctuation(')') {
            called = true;
            let mut depth = 1;
            end -= 1;
            while depth != 0 {
                end = end.checked_sub(1)?;
                match tokens[end].kind {
                    TokenKind::Punctuation(')') => depth += 1,
                    TokenKind::Punctuation('(') => depth -= 1,
                    _ => {}
                }
            }
        }
        end = end.checked_sub(1)?;
        segments.push((word(&tokens[end])?, called));
        if end == 0 {
            break false;
        }
        match tokens[end - 1].kind {
            TokenKind::Punctuation('.') => {}
            TokenKind::Punctuation('!') if bang.is_none() => bang = Some(segments.len()),
            TokenKind::Punctuation('!') => return None,
            _ => break false,
        }
        end -= 1;
        if implicit_member(&tokens[..end], tokens[end].range.start) {
            break true;
        }
    };
    segments.reverse();
    Some(Receiver {
        with,
        bang: bang.map(|from_right| segments.len() - from_right),
        members: segments,
    })
}

struct WithReceiver {
    kind: ReceiverType,
    form_key_owner: Option<FormKeyOwner>,
}

fn with_receiver(prefix: &str, symbols: &Symbols, context: &ModuleContext) -> Option<WithReceiver> {
    let tokens = tokenize(prefix).ok()?;
    let mut receivers: Vec<Option<WithReceiver>> = Vec::new();
    for statement in tokens.split_inclusive(|token| {
        matches!(token.kind, TokenKind::EndLine | TokenKind::Punctuation(':'))
    }) {
        let (end, statement) = statement.split_last()?;
        if end.kind == TokenKind::EndFile {
            break;
        }
        match statement {
            [head, ..] if is_word(head, "With") => {
                let resolved = receiver_chain(&statement[1..]).and_then(|receiver| {
                    let outer = receivers.last().and_then(Option::as_ref);
                    let kind = receiver.resolve_scoped(outer, symbols, context)?;
                    Some(WithReceiver {
                        kind,
                        form_key_owner: if receiver.bang.is_none() {
                            form_key_owner(&receiver.members, receiver.with, outer)
                        } else {
                            None
                        },
                    })
                });
                receivers.push(resolved);
            }
            [end, block] if is_word(end, "End") => {
                if is_word(block, "With") {
                    receivers.pop();
                } else if ["Sub", "Function", "Property"]
                    .iter()
                    .any(|name| is_word(block, name))
                {
                    receivers.clear();
                }
            }
            _ => {}
        }
    }
    receivers.pop().flatten()
}

fn project_module<'a>(context: &'a ModuleContext, name: &str) -> Option<&'a ProjectDefinitions> {
    context
        .project
        .iter()
        .find(|module| matches!(module.kind, ModuleKind::Standard | ModuleKind::Document)
            && module.name.eq_ignore_ascii_case(name))
}

fn class_members<'a>(
    name: &str,
    context: &'a ModuleContext,
    symbols: &'a Symbols,
) -> impl Iterator<Item = &'a Symbol> {
    let current = context
        .current_class
        .as_ref()
        .is_some_and(|class| class.eq_ignore_ascii_case(name))
        || context.current_form.as_deref().is_some_and(|form| form.eq_ignore_ascii_case(name));
    let other = context
        .project
        .iter()
        .find(|module| matches!(module.kind, ModuleKind::Class | ModuleKind::Form) && module.name == name);
    symbols
        .globals
        .values()
        .chain(symbols.procedures.values())
        .filter(move |symbol| current && symbol.public)
        .chain(other.into_iter().flat_map(|module| module.public.values()))
}

fn project_class(context: &ModuleContext, name: &str) -> bool {
    context
        .current_class
        .as_ref()
        .is_some_and(|class| class.eq_ignore_ascii_case(name))
        || context
            .project
            .iter()
            .any(|module| module.kind == ModuleKind::Class && module.name == name)
        || project_form_controls(context, name).is_some()
}

fn record_declaration<'a>(name: &str, context: &'a ModuleContext, symbols: &'a Symbols) -> Option<(&'a RecordDeclaration, Option<&'a ProjectDefinitions>)> {
    let (qualifier, name) = name.split_once('.').map_or((None, name), |(module, name)| (Some(module), name));
    if qualifier.is_none() && let Some(local) = symbols.records.get(name) {
        return Some((local, None));
    }
    let mut matches = context.project.iter()
        .filter(|module| module.kind == ModuleKind::Standard && qualifier.is_none_or(|name| module.name == name))
        .filter_map(|module| {
            let record = module.records.get(name).filter(|record| record.symbol.public)?;
            Some((record, Some(module)))
        });
    let first = matches.next()?;
    matches.next().is_none().then_some(first)
}

fn reference_type<'a>(context: &'a ModuleContext, name: &str) -> Option<&'a CatalogType> {
    let (library, name) = name
        .split_once('.')
        .map_or((None, name), |(library, name)| (Some(library), name));
    context
        .references
        .iter()
        .filter(|catalog| {
            catalog.name.eq_ignore_ascii_case(name)
                && library.is_none_or(|library| catalog.library.eq_ignore_ascii_case(library))
        })
        .min_by_key(|catalog| catalog.priority)
}

fn reference_binding_snapshot(context: &ModuleContext) -> super::references::ReferenceBindings {
    let mut values = BTreeMap::new();
    let mut enums = std::collections::BTreeSet::new();
    for catalog in context
        .references
        .iter()
        .filter(|catalog| catalog.enumeration)
    {
        let library = catalog.library.to_lowercase();
        let enumeration = catalog.name.to_lowercase();
        let first_definition = reference_type(context, &enumeration)
            .is_some_and(|entry| entry.priority == catalog.priority);
        let qualified = format!("{library}.{enumeration}");
        if reference_type(context, &qualified)
            .is_some_and(|entry| entry.priority == catalog.priority)
        {
            enums.insert(qualified);
        }
        if first_definition {
            enums.insert(enumeration.clone());
        }
        for member in &catalog.members {
            let Some(value) = member.enum_value else {
                continue;
            };
            let name = member.name.to_lowercase();
            values.entry(name.clone()).or_insert(value);
            values.entry(format!("{library}.{name}")).or_insert(value);
            values
                .entry(format!("{library}.{enumeration}.{name}"))
                .or_insert(value);
            if first_definition {
                values
                    .entry(format!("{enumeration}.{name}"))
                    .or_insert(value);
            }
        }
    }
    let mut objects = BTreeMap::new();
    for catalog in context.references.iter().filter(|item| item.object_type) {
        let name = catalog.name.to_lowercase();
        let qualified = format!("{}.{}", catalog.library.to_lowercase(), name);
        for key in [name, qualified.clone()] {
            if reference_type(context, &key).is_some_and(|entry| std::ptr::eq(entry, catalog)) {
                objects.insert(key, qualified.clone());
            }
        }
    }
    super::references::ReferenceBindings {
        longs: values.into(),
        enums: enums.into(),
        objects: objects.into(),
    }
}

fn registered_return<'a>(
    context: &'a ModuleContext,
    result: &CatalogReturn,
) -> Option<&'a CatalogType> {
    context
        .references
        .iter()
        .filter(|catalog| {
            catalog.library_id == result.library_id
                && catalog.name.eq_ignore_ascii_case(&result.name)
        })
        .min_by_key(|catalog| catalog.priority)
}

fn bind_receiver_type(kind: ReceiverType, context: &ModuleContext, symbols: &Symbols) -> ReceiverType {
    let ReceiverType::Class(name) = &kind else {
        return kind;
    };
    if record_declaration(name, context, symbols).is_some() {
        return ReceiverType::Record(name.clone());
    }
    if project_class(context, name) || source_enum(name, context, symbols).is_some() {
        return kind;
    }
    if let Some(catalog) = reference_type(context, name) {
        return if catalog.enumeration {
            kind
        } else {
            ReceiverType::Registered(CatalogReturn {
                library_id: catalog.library_id,
                name: catalog.name.clone(),
            })
        };
    }
    // Match the runtime's recorded names, including aliases from the project dir.
    if let Some(binding) = context.automation.iter().find(|class| class.name.to_lowercase() == *name) {
        let bound = match binding.object_type.as_str() {
            "RefEdit" => Kind::RefEdit,
            "Stream" => Kind::Stream,
            "Connection" => Kind::Connection,
            "Command" => Kind::Command,
            "Recordset" => Kind::Recordset,
            "Field" => Kind::Field,
            "Parameter" => Kind::Parameter,
            "Property" => Kind::Property,
            "Error" => Kind::Error,
            "Fields" => Kind::Fields,
            "Parameters" => Kind::Parameters,
            "Properties" => Kind::Properties,
            "Errors" => Kind::Errors,
            "DOMDocument60" => Kind::DOMDocument60,
            "IXMLDOMAttribute" => Kind::IXMLDOMAttribute,
            "IXMLDOMText" | "IXMLDOMCDATASection" => Kind::IXMLDOMText,
            "IXMLDOMCharacterData" | "IXMLDOMComment" => Kind::IXMLDOMCharacterData,
            "IXMLDOMProcessingInstruction" => Kind::IXMLDOMProcessingInstruction,
            "IXMLDOMDocumentFragment"
            | "IXMLDOMDocumentType" | "IXMLDOMEntity" | "IXMLDOMEntityReference" | "IXMLDOMNotation"
            | "IXMLDOMNode" => Kind::IXMLDOMNode,
            "IXMLDOMElement" => Kind::IXMLDOMElement,
            "IXMLDOMNodeList" => Kind::IXMLDOMNodeList,
            "IXMLDOMNamedNodeMap" => Kind::IXMLDOMNamedNodeMap,
            "IXMLDOMParseError" => Kind::IXMLDOMParseError,
            other => return declared_kind(other).map_or(kind, ReceiverType::Host),
        };
        return ReceiverType::Host(bound);
    }
    match name.split_once('.') {
        Some(("excel" | "msforms", _))
        | Some(("stdole", "stdpicture" | "ipicturedisp" | "picture"))
        | Some(("vba", "collection"))
        | Some(("office", "filedialog" | "filedialogfilters" | "filedialogfilter" | "filedialogselecteditems" | "fillformat" | "lineformat" | "colorformat"))
        | Some(("scripting", "dictionary" | "filesystemobject" | "file" | "folder" | "files" | "folders" | "textstream"))
        | Some(("stdole", "stdfont"))
        | Some(("vbscript_regexp_55" | "vbscript", "regexp" | "matchcollection" | "match" | "submatches"))
        | None => declared_kind(name).map_or(kind, ReceiverType::Host),
        Some(_) => kind,
    }
}

fn receiver_type(
    chain: &[(&str, bool)],
    symbols: &Symbols,
    context: &ModuleContext,
) -> Option<ReceiverType> {
    let (head, mut rest) = chain.split_first()?;
    let root = head.0.to_lowercase();
    let mut indexed = head.1;
    let mut kind = if let Some(symbol) = symbols
        .declaration(&root)
        .or_else(|| symbols.procedures.get(&root))
    {
        symbol.kind.clone()?
    } else if let Some(module) = (!indexed).then(|| project_module(context, &root)).flatten() {
        if let Some((member, tail)) = rest.split_first()
            && let Some(symbol) = module.public.get(&member.0.to_lowercase())
        {
            indexed = member.1;
            rest = tail;
            symbol.kind.clone()?
        } else {
            ReceiverType::Host(module.document?)
        }
    } else {
        let mut declarations = context
            .project
            .iter()
            .filter(|module| module.kind == ModuleKind::Standard)
            .filter_map(|module| module.public.get(&root));
        let declaration = declarations.next();
        if declarations.next().is_some() {
            return None;
        }
        if let Some(declaration) = declaration {
            declaration.kind.clone()?
        } else if !indexed && project_form_controls(context, &root).is_some() {
            ReceiverType::Class(root)
        } else {
            if root == "me" && context.current_class.is_some() {
                return member_path(rest, ReceiverType::Me, context, symbols);
            }
            ReceiverType::Host(match root.as_str() {
                "me" => context.me?,
                "application" => Kind::Application,
                "worksheetfunction" => Kind::WorksheetFunction,
                "activeworkbook" | "thisworkbook" => Kind::Workbook,
                "activewindow" => Kind::Window,
                "windows" => Kind::Windows,
                "workbooks" => Kind::Workbooks,
                "addins" => Kind::AddIns,
                "err" => Kind::Err,
                "activesheet" => Kind::Worksheet,
                "worksheets" => Kind::Worksheets,
                "sheets" => Kind::Sheets,
                "names" => Kind::Names,
                "range" | "cells" | "rows" | "columns" | "activecell" | "selection" => Kind::Range,
                "activecontrol" if context.me == Some(Kind::Form) => Kind::Control,
                name => context.controls.get(name)?.1,
            })
        }
    };
    kind = resolve_subscript(kind, indexed, context, symbols);
    member_path(rest, kind, context, symbols)
}

fn resolve_subscript(kind: ReceiverType, indexed: bool, context: &ModuleContext, symbols: &Symbols) -> ReceiverType {
    match bind_receiver_type(kind, context, symbols) {
        ReceiverType::Array(element) if indexed => bind_receiver_type(*element, context, symbols),
        ReceiverType::Host(host) if indexed => ReceiverType::Host(indexed_kind(host)),
        other => other,
    }
}

fn member_path(
    rest: &[(&str, bool)],
    mut kind: ReceiverType,
    context: &ModuleContext,
    symbols: &Symbols,
) -> Option<ReceiverType> {
    for (name, called) in rest {
        let mut indexed = *called;
        let member = match kind {
            ReceiverType::Array(_) => return None,
            ReceiverType::Me => symbols
                .globals
                .get(&name.to_lowercase())
                .or_else(|| symbols.procedures.get(&name.to_lowercase()))?
                .kind
                .clone()?,
            ReceiverType::Class(class) => {
                if let Some(symbol) = class_members(&class, context, symbols)
                    .find(|member| member.name.eq_ignore_ascii_case(name))
                {
                    symbol.kind.clone()?
                } else {
                    let controls = project_form_controls(context, &class)?;
                    if let Some((_, kind)) = controls.get(&name.to_lowercase()) {
                        ReceiverType::Host(*kind)
                    } else {
                        ReceiverType::Host(members(Kind::Form).iter()
                            .find(|member| member.name.eq_ignore_ascii_case(name))?.result?)
                    }
                }
            }
            ReceiverType::Record(record) => record_declaration(&record, context, symbols)?.0.fields.get(&name.to_lowercase())?.kind.clone()?,
            ReceiverType::Registered(result) => {
                let result = registered_return(context, &result)?
                    .members
                    .iter()
                    .filter(|member| member.name.eq_ignore_ascii_case(name))
                    .find_map(|member| member.result.as_ref())?;
                ReceiverType::Registered(result.clone())
            }
            ReceiverType::Host(host) => {
                let next = if host == Kind::Form
                    && let Some((_, kind)) = context.controls.get(&name.to_lowercase())
                {
                    *kind
                } else {
                    let entry = members(host)
                        .iter()
                        .find(|entry| entry.name.eq_ignore_ascii_case(name))?;
                    indexed &= !entry.returns_collection;
                    entry.result?
                };
                ReceiverType::Host(next)
            }
        };
        kind = resolve_subscript(member, indexed, context, symbols);
    }
    Some(kind)
}

fn indexed_kind(kind: Kind) -> Kind {
    match kind {
        Kind::FileDialogFilters => Kind::FileDialogFilter,
        Kind::Worksheets => Kind::Worksheet,
        Kind::Comments => Kind::Comment,
        Kind::CommentsThreaded => Kind::CommentThreaded,
        Kind::Hyperlinks => Kind::Hyperlink,
        Kind::DocumentProperties => Kind::DocumentProperty,
        Kind::Shapes | Kind::ShapeRange => Kind::Shape,
        Kind::PivotCaches => Kind::PivotCache,
        Kind::PivotTables => Kind::PivotTable,
        Kind::PivotFields => Kind::PivotField,
        Kind::PivotItems => Kind::PivotItem,
        Kind::ListObjects => Kind::ListObject,
        Kind::ListColumns => Kind::ListColumn,
        Kind::ListRows => Kind::ListRow,
        Kind::Names => Kind::Name,
        Kind::ChartObjects => Kind::ChartObject,
        Kind::Filters => Kind::Filter,
        Kind::SortFields => Kind::SortField,
        Kind::SeriesCollection => Kind::Series,
        Kind::ChartGroups => Kind::ChartGroup,
        Kind::Points => Kind::Point,
        Kind::DataLabels => Kind::DataLabel,
        Kind::Fields => Kind::Field,
        Kind::Parameters => Kind::Parameter,
        Kind::Properties => Kind::Property,
        Kind::Errors => Kind::Error,
        Kind::IXMLDOMNodeList | Kind::IXMLDOMNamedNodeMap => Kind::IXMLDOMNode,
        Kind::RegExpMatches => Kind::RegExpMatch,
        Kind::Axes => Kind::Axis,
        Kind::Areas => Kind::Range,
        Kind::Workbooks => Kind::Workbook,
        Kind::AddIns => Kind::AddIn,
        Kind::Windows => Kind::Window,
        Kind::Sheets => Kind::Worksheet,
        Kind::FormatConditions => Kind::FormatCondition,
        Kind::ColorScaleCriteria => Kind::ColorScaleCriterion,
        Kind::IconSets => Kind::IconSet,
        Kind::IconSet => Kind::Icon,
        Kind::IconCriteria => Kind::IconCriterion,
        Kind::Borders => Kind::Border,
        Kind::Controls => Kind::Control,
        _ => kind,
    }
}

type Candidate = (String, String, CompletionItemKind);

fn unique<T>(mut matches: impl Iterator<Item = T>) -> Option<T> {
    let first = matches.next()?;
    matches.next().is_none().then_some(first)
}

fn visible_enumerations<'a>(
    context: &'a ModuleContext,
    symbols: &'a Symbols,
) -> impl Iterator<Item = (&'a EnumDeclaration, Option<&'a ProjectDefinitions>)> {
    symbols.enumerations.values().map(|declaration| (declaration, None)).chain(
        context.project.iter().flat_map(|module| {
            module.enumerations.values().filter_map(move |declaration| {
                declaration.symbol.public.then_some((declaration, Some(module)))
            })
        }),
    )
}

fn source_enum<'a>(
    name: &str,
    context: &'a ModuleContext,
    symbols: &'a Symbols,
) -> Option<(&'a EnumDeclaration, Option<&'a ProjectDefinitions>)> {
    if let Some(local) = symbols.enumerations.get(name) {
        return Some((local, None));
    }
    unique(visible_enumerations(context, symbols).filter(|(declaration, _)| {
        declaration.symbol.name.eq_ignore_ascii_case(name)
    }))
}

fn source_enum_receiver<'a>(
    receiver: &Receiver<'_>,
    context: &'a ModuleContext,
    symbols: &'a Symbols,
) -> Option<(&'a EnumDeclaration, Option<&'a ProjectDefinitions>)> {
    let name = receiver.explicit_name()?.to_lowercase();
    if symbols.declaration(&name).is_some()
        || symbols.procedures.contains_key(&name)
        || project_module(context, &name).is_some()
    {
        return None;
    }
    source_enum(&name, context, symbols)
}

fn source_enum_constant<'a>(
    name: &str,
    context: &'a ModuleContext,
    symbols: &'a Symbols,
) -> Option<(&'a Symbol, Option<&'a ProjectDefinitions>)> {
    let local = unique(symbols.enumerations.values().filter_map(|declaration| declaration.members.get(name)));
    if let Some(local) = local {
        return Some((local, None));
    }
    unique(visible_enumerations(context, symbols).filter_map(|(declaration, owner)| {
        declaration.members.get(name).map(|member| (member, owner))
    }))
}

fn enum_scope<'a>(
    receiver: &Receiver<'_>,
    symbols: &Symbols,
    context: &'a ModuleContext,
) -> Option<Vec<&'a CatalogType>> {
    let [(head, false), rest @ ..] = receiver.members.as_slice() else {
        return None;
    };
    let key = head.to_lowercase();
    if receiver.with
        || receiver.bang.is_some()
        || symbols.declaration(&key).is_some()
        || symbols.procedures.contains_key(&key)
        || project_class(context, &key)
        || project_module(context, &key).is_some()
        || source_enum(&key, context, symbols).is_some()
    {
        return None;
    }
    match rest {
        [] => {
            if let Some(catalog) = reference_type(context, &key)
                && catalog.enumeration
            {
                return Some(vec![catalog]);
            }
            let library: Vec<_> = context
                .references
                .iter()
                .filter(|catalog| catalog.enumeration && catalog.library.eq_ignore_ascii_case(head))
                .collect();
            (!library.is_empty()).then_some(library)
        }
        [(name, false)] => reference_type(context, &format!("{head}.{name}"))
            .filter(|catalog| catalog.enumeration)
            .map(|catalog| vec![catalog]),
        _ => None,
    }
}

fn candidates(
    source: &str,
    offset: usize,
    context: &ModuleContext,
) -> Option<(usize, Vec<Candidate>)> {
    let before = source.get(..offset)?;
    let (line_start, _) = logical_line_at(source, offset)?;
    let line = &before[line_start..];
    // Suppress completion after comments or while typing a quoted literal.
    let tokens = tokenize(line).ok()?;
    let last = tokens
        .iter()
        .rev()
        .find(|token| token.kind != TokenKind::EndFile);
    let tail = &line[last.map_or(0, |token| token.range.end)..];
    if super::physical_lines(tail).any(|line| !line.trim().is_empty() && !continues_on_next_line(line)) {
        return None;
    }
    let start = before
        .char_indices()
        .rev()
        .find(|(_, ch)| !ch.is_alphanumeric() && *ch != '_')
        .map_or(0, |(index, ch)| index + ch.len_utf8());
    let prefix = &before[start..].to_lowercase();
    let preceding = before[..start].trim_end();
    let mut result = BTreeMap::new();
    let mut insert = |name: &str, detail: &str, kind| {
        let key = name.to_lowercase();
        if key.starts_with(prefix) && key != *prefix {
            result
                .entry(key)
                .or_insert_with(|| (name.to_owned(), detail.to_owned(), kind));
        }
    };

    let symbols = project_symbols(source, offset, &context.project, context.me);
    let tokens = tokenize(before.get(line_start..start)?).ok()?;
    if let Some((resume, on_error)) = branch_target(&tokens[..tokens.len().checked_sub(1)?])
        && let Some(body) = symbols.procedure_body.clone()
    {
        if resume {
            insert("Next", "Resume", CompletionItemKind::KEYWORD);
        }
        if on_error {
            insert("0", "On Error GoTo", CompletionItemKind::KEYWORD);
        }
        for (_, line) in logical_lines(source.get(body)?) {
            if let Some(label) = declaration_label(line) {
                let spelling = &line[label.range.start..label.range.end];
                insert(spelling, "VBA", CompletionItemKind::REFERENCE);
            }
        }
        return Some((start, result.into_values().collect()));
    }
    let receiver_prefix = tokens[..tokens.len().checked_sub(1)?].split_last();
    let bang = receiver_prefix.and_then(|(last, _)| match last.kind {
        TokenKind::Punctuation('!') => Some(last.range.start),
        TokenKind::Word(word) if word.ends_with('!') => Some(last.range.end - 1),
        _ => None,
    });
    if let Some(bang) = bang {
        let receiver_source = &before[..line_start + bang];
        let tokens = tokenize(&receiver_source[line_start..]).ok()?;
        let receiver = Receiver::before_member(&tokens[..tokens.len().checked_sub(1)?], bang)?;
        let outer = if receiver.with {
            with_receiver(receiver_source, &symbols, context)
        } else {
            None
        };
        if context.me == Some(Kind::Form)
            && receiver.bang.is_none()
            && form_key_owner(&receiver.members, receiver.with, outer.as_ref()).is_some()
        {
            for key in &context.form_control_keys {
                if let Some((name, _)) = context.controls.get(key) {
                    insert(name, "UserForm Controls", CompletionItemKind::FIELD);
                }
            }
        }
    } else if let Some((dot, tokens)) = receiver_prefix
        && dot.kind == TokenKind::Punctuation('.')
    {
        let receiver = Receiver::before_member(tokens, dot.range.start)?;
        if let Some(library) = receiver.explicit_name()
            && tokens
                .iter()
                .rev()
                .nth(1)
                .and_then(word)
                .is_some_and(|word| {
                    word.eq_ignore_ascii_case("As") || word.eq_ignore_ascii_case("New")
                })
        {
            let constructing = tokens
                .iter()
                .rev()
                .nth(1)
                .and_then(word)
                .is_some_and(|word| word.eq_ignore_ascii_case("New"));
            for class in context.automation.iter() {
                if let Some((owner, name)) = class.name.split_once('.')
                    && owner.to_lowercase() == library.to_lowercase()
                    && (!constructing || !class.program_id.is_empty())
                {
                    insert(name, owner, CompletionItemKind::CLASS);
                }
            }
            for catalog in context.references.iter().filter(|catalog| {
                catalog.library.eq_ignore_ascii_case(library)
                    && (!constructing || !catalog.enumeration)
            }) {
                insert(
                    &catalog.name,
                    &catalog.library,
                    CompletionItemKind::TYPE_PARAMETER,
                );
            }
        } else if receiver
            .explicit_name()
            .is_some_and(|name| name.eq_ignore_ascii_case("vba"))
        {
            for name in [
                "CByte",
                "CSng",
                "CInt",
                "CLng",
                "CLngPtr",
                "CLngLng",
                "CBool",
                "CDbl",
                "CCur",
                "CDate",
                "DateSerial",
                "Date",
                "Time",
                "Now",
                "Date$",
                "Time$",
                "Timer",
                "Rnd",
                "Round",
                "Randomize",
                "TimeSerial",
                "DateAdd",
                "DateDiff",
                "Weekday",
                "WeekdayName",
                "MonthName",
                "DatePart",
                "Format",
                "FormatDateTime",
                "FormatCurrency",
                "FormatNumber",
                "FormatPercent",
                "Partition",
                "Environ",
                "CallByName",
                "DateValue",
                "TimeValue",
                "Year",
                "Month",
                "Day",
                "Hour",
                "Minute",
                "Second",
                "IsDate",
                "IsNumeric",
                "CDec",
                "CVar",
                "CStr",
                "IIf",
                "Choose",
                "Switch",
                "IsEmpty",
                "IsNull",
                "IsMissing",
                "IsObject",
                "TypeName",
                "VarType",
                "Erl",
                "Trim",
                "LTrim",
                "RTrim",
                "Left",
                "Right",
                "Mid",
                "Len",
                "LenB",
                "Array",
                "IsArray",
                "LBound",
                "UBound",
                "Split",
                "Filter",
                "InStr",
                "InStrB",
                "InStrRev",
                "Replace",
                "StrComp",
                "StrConv",
                "StrReverse",
                "LCase",
                "UCase",
                "Join",
                "Abs",
                "Sgn",
                "Atn",
                "Cos",
                "Exp",
                "Log",
                "Sin",
                "Sqr",
                "Tan",
                "Int",
                "Fix",
                "AscB",
                "AscW",
                "ChrB",
                "ChrW",
                "Space",
            ] {
                insert(name, "VBA", CompletionItemKind::FUNCTION);
            }
            for name in ["vbMethod", "vbGet", "vbLet", "vbSet"] {
                insert(name, "VbCallType", CompletionItemKind::CONSTANT);
            }
            for &(name, detail) in FINANCIAL_FUNCTIONS {
                insert(name, detail, CompletionItemKind::FUNCTION);
            }
        } else if let Some(name) = receiver.explicit_name()
            && symbols.declaration(&name.to_lowercase()).is_none()
            && !symbols.procedures.contains_key(&name.to_lowercase())
            && let Some(module) = project_module(context, name)
        {
            for member in module.public.values() {
                insert(&member.name, "VBA", CompletionItemKind::REFERENCE);
            }
            for record in module.records.values().filter(|record| record.symbol.public) {
                insert(&record.symbol.name, "Type", CompletionItemKind::STRUCT);
            }
            if let Some(kind) = module.document {
                for member in members(kind) {
                    insert(member.name, member.detail, CompletionItemKind::PROPERTY);
                }
            }
        } else if let Some((enumeration, _)) = source_enum_receiver(&receiver, context, &symbols) {
            for member in enumeration.members.values() {
                insert(&member.name, &enumeration.symbol.name, CompletionItemKind::ENUM_MEMBER);
            }
        } else if let Some(enums) = enum_scope(&receiver, &symbols, context) {
            for catalog in enums {
                for member in catalog
                    .members
                    .iter()
                    .filter(|member| member.kind == CompletionItemKind::CONSTANT)
                {
                    insert(&member.name, &member.detail, member.kind);
                }
            }
        } else {
            let kind = receiver.resolve(preceding, &symbols, context)?;
            match kind {
                ReceiverType::Array(_) => return None,
                ReceiverType::Class(class) => {
                    for member in class_members(&class, context, &symbols) {
                        insert(&member.name, "VBA", CompletionItemKind::PROPERTY);
                    }
                    if let Some(controls) = project_form_controls(context, &class) {
                        for (name, _) in controls.values() {
                            insert(name, "MSForms", CompletionItemKind::FIELD);
                        }
                        for entry in members(Kind::Form) {
                            insert(entry.name, entry.detail, CompletionItemKind::PROPERTY);
                        }
                    }
                }
                ReceiverType::Record(name) => {
                    for field in record_declaration(&name, context, &symbols)?.0.fields.values() {
                        insert(&field.name, "VBA", CompletionItemKind::FIELD);
                    }
                }
                ReceiverType::Registered(result) => {
                    for member in &registered_return(context, &result)?.members {
                        insert(&member.name, &member.detail, member.kind);
                    }
                }
                ReceiverType::Me => {
                    for member in symbols.globals.values().chain(symbols.procedures.values()) {
                        insert(&member.name, "VBA", CompletionItemKind::PROPERTY);
                    }
                }
                ReceiverType::Host(kind) => {
                    for entry in members(kind) {
                        insert(entry.name, entry.detail, CompletionItemKind::PROPERTY);
                    }
                    if kind == Kind::WorksheetFunction {
                        for &(name, formula, result) in crate::vba_host::worksheet_function_catalog::METHODS {
                            if let Some(signature) = crate::vba_host::worksheet_function_catalog::method_signature(formula, result) {
                                insert(name, &signature, CompletionItemKind::METHOD);
                            }
                        }
                    }
                    match kind {
                        Kind::ListBox => insert(
                            "Selected",
                            "(Index) As Boolean",
                            CompletionItemKind::PROPERTY,
                        ),
                        Kind::ComboBox => insert("Style", "Long", CompletionItemKind::PROPERTY),
                        _ => {}
                    }
                    if matches!(kind, Kind::TextBox | Kind::ComboBox | Kind::ListBox | Kind::Toggle) {
                        insert("Locked", "Boolean", CompletionItemKind::PROPERTY);
                    }
                    if matches!(kind, Kind::TextBox | Kind::ComboBox) {
                        insert("EnterFieldBehavior", "fmEnterFieldBehavior", CompletionItemKind::PROPERTY);
                        insert("MaxLength", "Long", CompletionItemKind::PROPERTY);
                        insert("AutoTab", "Boolean", CompletionItemKind::PROPERTY);
                        insert("TextLength", "Long", CompletionItemKind::PROPERTY);
                    }
                    if matches!(kind, Kind::Label | Kind::TextBox | Kind::ComboBox) {
                        insert("TextAlign", "fmTextAlign", CompletionItemKind::PROPERTY);
                    }
                    if kind == Kind::TextBox {
                        for name in ["MultiLine", "WordWrap", "EnterKeyBehavior", "TabKeyBehavior"] {
                            insert(name, "Boolean", CompletionItemKind::PROPERTY);
                        }
                    }
                    if kind == Kind::ComboBox {
                        insert("MatchFound", "Boolean", CompletionItemKind::PROPERTY);
                        insert("MatchRequired", "Boolean", CompletionItemKind::PROPERTY);
                    }
                    if matches!(
                        kind,
                        Kind::Frame
                            | Kind::TextBox
                            | Kind::RefEdit
                            | Kind::ListBox
                            | Kind::ComboBox
                            | Kind::Toggle
                            | Kind::SpinButton
                            | Kind::ScrollBar
                            | Kind::CommandButton
                            | Kind::TabStrip
                            | Kind::MultiPage
                    ) {
                        insert("SetFocus", "Sub", CompletionItemKind::METHOD);
                    }
                    if matches!(
                        kind,
                        Kind::Frame
                            | Kind::TextBox
                            | Kind::RefEdit
                            | Kind::ListBox
                            | Kind::ComboBox
                            | Kind::Toggle
                            | Kind::SpinButton
                            | Kind::ScrollBar
                            | Kind::CommandButton
                            | Kind::Control
                    ) {
                        for name in ["Left", "Top", "Width", "Height"] {
                            insert(name, "Single", CompletionItemKind::PROPERTY);
                        }
                        for name in ["Tag", "ControlTipText"] {
                            insert(name, "String", CompletionItemKind::PROPERTY);
                        }
                    }
                    if kind == Kind::Form {
                        for (name, _) in context.controls.values() {
                            insert(name, "UserForm", CompletionItemKind::FIELD);
                        }
                    }
                }
            }
        }
    } else {
        let before_prefix = start - (before.len() - line.len());
        let previous_word = tokens
            .iter()
            .filter(|token| {
                token.range.end <= before_prefix && token.range.start != token.range.end
            })
            .next_back()
            .and_then(word);
        if previous_word.is_some_and(|word| {
            ["As", "New"]
                .iter()
                .any(|keyword| word.eq_ignore_ascii_case(keyword))
        }) {
            let constructing = previous_word.is_some_and(|word| word.eq_ignore_ascii_case("New"));
            for class in context.project.iter().filter(|module| matches!(module.kind, ModuleKind::Class | ModuleKind::Form)) {
                insert(&class.spelling, "VBA", CompletionItemKind::CLASS);
            }
            if let Some(name) = context.current_class.as_ref().or(context.current_form.as_ref()) {
                insert(name, "VBA", CompletionItemKind::CLASS);
            }
            if !constructing {
                for (enumeration, _) in visible_enumerations(context, &symbols) {
                    let name = &enumeration.symbol.name;
                    if source_enum(&name.to_lowercase(), context, &symbols).is_some() {
                        insert(name, "VBA Enum", CompletionItemKind::ENUM);
                    }
                }
            }
            for class in context.automation.iter() {
                if constructing && class.program_id.is_empty() {
                    continue;
                }
                if let Some((library, _)) = class.name.split_once('.') {
                    insert(library, "VBA reference", CompletionItemKind::MODULE);
                } else {
                    insert(&class.name, &class.object_type, CompletionItemKind::CLASS);
                }
            }
            for catalog in context.references.iter() {
                insert(
                    &catalog.library,
                    "VBA reference",
                    CompletionItemKind::MODULE,
                );
                if (!constructing || !catalog.enumeration)
                    && reference_type(context, &catalog.name)
                        .is_some_and(|selected| selected.priority == catalog.priority)
                {
                    insert(
                        &catalog.name,
                        &catalog.library,
                        CompletionItemKind::TYPE_PARAMETER,
                    );
                }
            }
            if previous_word.is_some_and(|word| word.eq_ignore_ascii_case("As")) {
                for record in symbols.records.values() {
                    insert(&record.symbol.name, "Type", CompletionItemKind::STRUCT);
                }
                for module in context.project.iter().filter(|module| module.kind == ModuleKind::Standard) {
                    for (name, record) in &module.records {
                        if record.symbol.public && record_declaration(name, context, &symbols).is_some_and(|(_, owner)| owner.is_some_and(|owner| owner.module == module.module)) {
                            insert(&record.symbol.name, "Type", CompletionItemKind::STRUCT);
                        }
                    }
                }
                for kind in [
                    "Boolean",
                    "Byte",
                    "Currency",
                    "Date",
                    "Double",
                    "Integer",
                    "Long",
                    "LongPtr",
                    "Object",
                    "Single",
                    "String",
                    "Variant",
                    "Range",
                    "Workbook",
                    "Worksheet",
                ] {
                    insert(kind, "VBA", CompletionItemKind::TYPE_PARAMETER);
                }
                if cfg!(target_pointer_width = "64") {
                    insert("LongLong", "VBA", CompletionItemKind::TYPE_PARAMETER);
                }
            }
            return Some((start, result.into_values().collect()));
        }
        if prefix.is_empty() {
            return None;
        }
        for symbol in symbols.locals.values().chain(symbols.globals.values()) {
            insert(&symbol.name, "VBA", CompletionItemKind::VARIABLE);
        }
        for symbol in symbols.procedures.values() {
            insert(&symbol.name, "VBA", CompletionItemKind::FUNCTION);
        }
        if context.me == Some(Kind::Form) {
            insert("ActiveControl", "Control", CompletionItemKind::PROPERTY);
        }
        let mut public = BTreeMap::new();
        for module in context.project.iter().filter(|module| module.kind == ModuleKind::Standard) {
            for (key, symbol) in &module.public {
                if key.starts_with(prefix) {
                    public
                        .entry(key)
                        .and_modify(|symbol| *symbol = None)
                        .or_insert(Some(symbol));
                }
            }
        }
        for symbol in public.into_values().flatten() {
            insert(&symbol.name, "VBA", CompletionItemKind::REFERENCE);
        }
        for module in context.project.iter().filter(|module| module.document.is_some()) {
            insert(&module.spelling, "VBA document", CompletionItemKind::REFERENCE);
        }
        for (enumeration, _) in visible_enumerations(context, &symbols) {
            for (name, member) in &enumeration.members {
                if name.starts_with(prefix)
                    && source_enum_constant(name, context, &symbols)
                        .is_some_and(|(selected, _)| std::ptr::eq(selected, member))
                {
                    insert(&member.name, &enumeration.symbol.name, CompletionItemKind::ENUM_MEMBER);
                }
            }
        }
        for catalog in context
            .references
            .iter()
            .filter(|catalog| catalog.enumeration)
        {
            for member in catalog
                .members
                .iter()
                .filter(|member| member.kind == CompletionItemKind::CONSTANT)
            {
                insert(&member.name, &member.detail, member.kind);
            }
        }
        for name in ["vbMethod", "vbGet", "vbLet", "vbSet"] {
            insert(name, "VbCallType", CompletionItemKind::CONSTANT);
        }
        for name in [
            "Dim",
            "Set",
            "Static",
            "Property",
            "Sub",
            "Function",
            "If",
            "Else",
            "End",
            "Select",
            "Case",
            "For",
            "Each",
            "Next",
            "With",
            "Do",
            "Loop",
            "Exit",
            "On Error",
            "Error",
            "Resume",
            "GoTo",
            "GoSub",
            "Stop",
            "Debug.Print",
            "Err",
            "Erl",
            "vbObjectError",
            "Application",
            "ThisWorkbook",
            "Workbooks",
            "ActiveWorkbook",
            "ActiveSheet",
            "Collection",
            "Worksheets",
            "Range",
            "Cells",
            "Variant",
            "Boolean",
            "Byte",
            "Single",
            "Double",
            "Currency",
            "Date",
            "Integer",
            "Long",
            "LongPtr",
            "LongLong",
            "String",
            "Object",
            "Workbook",
            "Worksheet",
            "CByte",
            "CSng",
            "CInt",
            "CLng",
            "CLngPtr",
            "CLngLng",
            "CBool",
            "CDbl",
            "CCur",
            "CDate",
            "DateSerial",
            "Date",
            "Time",
            "Now",
            "Timer",
            "Rnd",
            "Round",
            "Randomize",
            "TimeSerial",
            "DateAdd",
            "DateDiff",
            "Weekday",
            "WeekdayName",
            "MonthName",
            "DatePart",
            "Format",
            "FormatDateTime",
            "FormatCurrency",
            "FormatNumber",
            "FormatPercent",
            "Partition",
            "Environ",
            "CallByName",
            "DateValue",
            "TimeValue",
            "Year",
            "Month",
            "Day",
            "Hour",
            "Minute",
            "Second",
            "IsDate",
            "IsNumeric",
            "CDec",
            "CVar",
            "CStr",
            "Trim",
            "Left",
            "Right",
            "Mid",
            "Len",
            "LenB",
            "Array",
            "IsArray",
            "LBound",
            "UBound",
            "Split",
            "Filter",
            "InStr",
            "InStrB",
            "InStrRev",
            "Replace",
            "StrComp",
            "StrConv",
            "StrReverse",
            "LCase",
            "UCase",
            "Join",
            "IIf",
            "Choose",
            "Switch",
            "IsObject",
            "TypeName",
            "Abs",
            "Sgn",
            "Atn",
            "Cos",
            "Exp",
            "Log",
            "Sin",
            "Sqr",
            "Tan",
            "Int",
            "Fix",
            "AscB",
            "AscW",
            "ChrB",
            "ChrW",
            "Space",
            "CreateObject",
            "GetObject",
            "FileCopy",
        ] {
            insert(name, "VBA", CompletionItemKind::KEYWORD);
        }
        for &(name, detail) in FINANCIAL_FUNCTIONS {
            insert(name, detail, CompletionItemKind::FUNCTION);
        }
        for name in [
            "xlFillCopy",
            "xlFillDays",
            "xlFillDefault",
            "xlFillFormats",
            "xlFillMonths",
            "xlFillSeries",
            "xlFillValues",
            "xlFillWeekdays",
            "xlFillYears",
            "xlGrowthTrend",
            "xlLegendPositionBottom",
            "xlLegendPositionCorner",
            "xlLegendPositionCustom",
            "xlLegendPositionLeft",
            "xlLegendPositionRight",
            "xlLegendPositionTop",
            "xlFreeFloating",
            "xlMove",
            "xlMoveAndSize",
            "xlColumns",
            "xlRows",
            "xlNotPlotted",
            "xlZero",
            "xlInterpolated",
            "xlCategory",
            "xlValue",
            "xlSeriesAxis",
            "xlPrimary",
            "xlSecondary",
            "xlLinearTrend",
        ] {
            insert(name, "XlAutoFillType", CompletionItemKind::CONSTANT);
        }
        for name in [
            "xlAnd",
            "xlOr",
            "xlTop10Items",
            "xlBottom10Items",
            "xlTop10Percent",
            "xlBottom10Percent",
            "xlFilterValues",
            "xlFilterCellColor",
            "xlFilterFontColor",
            "xlFilterDynamic",
        ] {
            insert(name, "XlAutoFilterOperator", CompletionItemKind::CONSTANT);
        }
        for &(name, _) in crate::vba_host::auto_filter::DYNAMIC_CRITERIA {
            insert(
                name,
                "XlDynamicFilterCriteria",
                CompletionItemKind::CONSTANT,
            );
        }
        for name in ["xlFilterInPlace", "xlFilterCopy"] {
            insert(name, "XlFilterAction", CompletionItemKind::CONSTANT);
        }
    }
    Some((start, result.into_values().take(80).collect()))
}

// Only offer workbook names in a ListObjects/Columns index. Imported SQL
// tables do not necessarily exist in the open workbook.
fn table_index_edits(
    source: &str,
    offset: usize,
    context: &ModuleContext,
) -> Option<(std::ops::Range<usize>, Vec<Candidate>)> {
    let tables = &context.active_sheet_tables;
    if tables.is_empty() {
        return None;
    }
    let (line_start, _) = logical_line_at(source, offset)?;
    let before = source.get(line_start..offset)?;
    let quote = before.rfind('"')?;
    let tokens = tokenize(&before[..quote]).ok()?;
    let mut code = tokens.iter().rev().filter(|t| t.kind != TokenKind::EndFile);
    let open = code.next()?;
    if open.kind != TokenKind::Punctuation('(') || !before[open.range.end..quote].trim().is_empty()
    {
        return None;
    }
    let method = code.next()?;
    if code.next()?.kind != TokenKind::Punctuation('.') {
        return None;
    }
    let (names, kind, detail) = if is_word(method, "ListColumns") {
        if code.next()?.kind != TokenKind::Punctuation(')') {
            return None;
        }
        let TokenKind::Text(table) = &code.next()?.kind else {
            return None;
        };
        if code.next()?.kind != TokenKind::Punctuation('(') || !is_word(code.next()?, "ListObjects")
        {
            return None;
        }
        if code.next()?.kind != TokenKind::Punctuation('.') {
            return None;
        }
        let columns = &tables.get(&table.to_lowercase())?.1;
        (
            columns.iter().collect::<Vec<_>>(),
            CompletionItemKind::FIELD,
            "ListColumn",
        )
    } else if is_word(method, "ListObjects") {
        (
            tables.values().map(|(name, _)| name).collect(),
            CompletionItemKind::REFERENCE,
            "ListObject",
        )
    } else {
        return None;
    };
    let receiver = code.next()?;
    if !is_word(receiver, "ActiveSheet")
        || code
            .next()
            .is_some_and(|t| t.kind == TokenKind::Punctuation('.'))
    {
        return None;
    }
    let prefix = before[quote + 1..].to_lowercase();
    let mut items = Vec::new();
    for name in names {
        if name.to_lowercase().starts_with(&prefix) && !name.contains(['\r', '\n']) {
            items.push((name.clone(), detail.to_owned(), kind));
        }
    }
    let suffix = source.get(offset..)?.split(['\n', '\r']).next()?;
    let mut quotes = suffix.match_indices('"').peekable();
    let mut end = offset;
    while let Some((index, _)) = quotes.next() {
        if quotes.next_if(|(next, _)| *next == index + 1).is_none() {
            end += index;
            break;
        }
    }
    (!items.is_empty()).then_some((line_start + quote + 1..end, items))
}

fn items_at(
    rope: &ropey::Rope,
    offset: usize,
    context: &ModuleContext,
) -> Option<(usize, Vec<CompletionItem>)> {
    let text = rope.to_string();
    let (edit, candidates) =
        super::embedded_sql::completion_edits(&text, offset, &context.sql_tables)
            .map(|(edit, items)| {
                (
                    edit,
                    items
                        .into_iter()
                        .map(|(label, kind)| {
                            use super::embedded_sql::SuggestionKind;
                            let kind = match kind {
                                SuggestionKind::Keyword => CompletionItemKind::KEYWORD,
                                SuggestionKind::Function => CompletionItemKind::FUNCTION,
                                SuggestionKind::Query => CompletionItemKind::REFERENCE,
                                SuggestionKind::Column => CompletionItemKind::FIELD,
                                SuggestionKind::Variable => CompletionItemKind::VARIABLE,
                            };
                            (label, "SQL".to_owned(), kind)
                        })
                        .collect(),
                )
            })
            .or_else(|| table_index_edits(&text, offset, context))
            .or_else(|| {
                let (start, items) = candidates(&text, offset, context)?;
                let suffix = text.get(offset..)?;
                let end = offset
                    + suffix
                        .find(|ch: char| ch != '_' && !ch.is_alphanumeric())
                        .unwrap_or(suffix.len());
                Some((start..end, items))
            })?;
    let range = lsp_types::Range::new(
        rope.offset_to_position(edit.start),
        rope.offset_to_position(edit.end),
    );
    let items = candidates
        .into_iter()
        .take(80)
        .map(|(label, detail, kind)| CompletionItem {
            text_edit: Some(CompletionTextEdit::Edit(TextEdit {
                range,
                new_text: if matches!(detail.as_str(), "ListColumn" | "ListObject") && text[..edit.start].ends_with('"') {
                    label.replace('"', "\"\"")
                } else {
                    label.clone()
                },
            })),
            label,
            kind: Some(kind),
            detail: (!detail.is_empty()).then_some(detail),
            ..Default::default()
        })
        .collect();
    Some((edit.start, items))
}

impl EditorCompletions {
    pub(crate) fn definition_destination(
        &self,
        editor: &EditorState,
    ) -> Option<(Option<usize>, lsp_types::Position)> {
        let source = editor.text();
        let offset = source.position_to_offset(&editor.cursor_position());
        let link = definition_link(source, offset, &self.context.borrow())?;
        let uri = link.target_uri.as_str();
        let module = if uri == "vba://current-module" {
            None
        } else {
            Some(uri.strip_prefix("vba://project-module/")?.parse().ok()?)
        };
        Some((module, link.target_selection_range.start))
    }

    pub(crate) fn reference_definition_at(&self, editor: &EditorState) -> Option<String> {
        let source = editor.text();
        let offset = source.position_to_offset(&editor.cursor_position());
        reference_definition(&source.to_string(), offset, &self.context.borrow())
    }

    pub(crate) fn install(
        self: &Rc<Self>,
        editor: &mut EditorState,
        cx: &mut Context<EditorState>,
    ) {
        editor.set_highlighter_factory(
            crate::code_highlighting::factory("vba", super::highlighting::spans),
            cx,
        );
        editor.lsp_mut().completion_provider = Some(self.clone());
        editor.lsp_mut().definition_provider = Some(self.clone());
        editor.lsp_mut().hover_provider = Some(self.clone());
    }

    pub(crate) fn present(
        &self,
        editor: &mut EditorState,
        window: &mut Window,
        cx: &mut Context<EditorState>,
    ) {
        if let Some((start, items)) =
            items_at(editor.text(), editor.cursor(), &self.context.borrow())
        {
            editor.focus(window, cx);
            editor.present_completion_items(start, "", items, cx);
        } else {
            editor.dismiss_completion_overlay(cx);
        }
    }
}

impl CompletionProvider for EditorCompletions {
    fn completions(
        &self,
        rope: &ropey::Rope,
        offset: usize,
        _: CompletionContext,
        _: &mut Window,
        cx: &mut App,
    ) -> Task<anyhow::Result<CompletionResponse>> {
        let context = self.context.borrow().clone();
        let rope = rope.clone();
        cx.background_spawn(async move {
            let items = items_at(&rope, offset, &context).map_or_else(Vec::new, |(_, items)| items);
            Ok(CompletionResponse::Array(items))
        })
    }

    fn is_completion_trigger(&self, _: usize, text: &str, _: &mut App) -> bool {
        text.chars().next().is_some_and(|ch| {
            (ch == '.'
                || ch == '"'
                || ch == '_'
                || ch.is_alphanumeric()
                || ch == '!' && self.context.borrow().me == Some(Kind::Form))
                && text.chars().count() == 1
        })
    }
}

struct DefinitionUse<'a> {
    name: String,
    receiver: Option<Receiver<'a>>,
    type_name: bool,
    enum_type_name: bool,
    module_qualifier: bool,
    property_write: Option<PropertyWrite>,
    origin: Range<usize>,
}

fn property_write_at(tokens: &[Token<'_>], index: usize) -> Option<PropertyWrite> {
    let mut depth = 0usize;
    let mut start = 0;
    for (index, token) in tokens[..index].iter().enumerate() {
        match token.kind {
            TokenKind::Punctuation('(') => depth += 1,
            TokenKind::Punctuation(')') => depth = depth.saturating_sub(1),
            TokenKind::Punctuation(':') if depth == 0 => start = index + 1,
            _ if depth == 0 && (is_word(token, "Then") || is_word(token, "Else")) => start = index + 1,
            _ => {}
        }
    }
    let mut receiver = &tokens[start..index];
    let write = if receiver.first().is_some_and(|token| is_word(token, "Set")) {
        receiver = &receiver[1..];
        PropertyWrite::Set
    } else {
        if receiver.first().is_some_and(|token| is_word(token, "Let")) {
            receiver = &receiver[1..];
        }
        PropertyWrite::Let
    };
    let mut expect_name = true;
    let mut depth = 0usize;
    for token in receiver {
        match token.kind {
            TokenKind::Punctuation('(') if depth > 0 || !expect_name => depth += 1,
            TokenKind::Punctuation(')') if depth > 0 => depth -= 1,
            _ if depth > 0 => {}
            TokenKind::Word(_) if expect_name => expect_name = false,
            TokenKind::Punctuation('.') if !expect_name || receiver.first() == Some(token) => expect_name = true,
            _ => return None,
        }
    }
    if !expect_name || depth != 0 {
        return None;
    }
    for token in &tokens[index + 1..] {
        match token.kind {
            TokenKind::Punctuation('(') => depth += 1,
            TokenKind::Punctuation(')') if depth > 0 => depth -= 1,
            _ if depth > 0 => {}
            TokenKind::Operator("=") => return Some(write),
            _ => return None,
        }
    }
    None
}

fn definition_use(source: &str, offset: usize) -> Option<DefinitionUse<'_>> {
    let (line_start, line) = logical_line_at(source, offset)?;
    let tokens = tokenize(line).ok()?;
    let index = tokens.iter().position(|token| {
        word(token).is_some()
            && (line_start + token.range.start..=line_start + token.range.end).contains(&offset)
    })?;
    let receiver = if index > 0 && tokens[index - 1].kind == TokenKind::Punctuation('.') {
        Some(Receiver::before_member(
            &tokens[..index - 1],
            tokens[index - 1].range.start,
        )?)
    } else {
        None
    };
    let prefix_len = if receiver.as_ref().and_then(Receiver::explicit_name).is_some() {
        3
    } else {
        1
    };
    let previous = index.checked_sub(prefix_len).and_then(|index| tokens.get(index)).and_then(word);
    let type_name = previous.is_some_and(|previous| {
        ["as", "new", "implements"].iter().any(|keyword| previous.eq_ignore_ascii_case(keyword))
            || previous.eq_ignore_ascii_case("is")
                && tokens[..index].iter().filter_map(word).any(|name| name.eq_ignore_ascii_case("typeof"))
    });
    let module_qualifier = receiver.is_none()
        && tokens.get(index + 1).is_some_and(|next| next.kind == TokenKind::Punctuation('.'));
    let token = &tokens[index];
    Some(DefinitionUse {
        name: word(token)?.to_lowercase(),
        receiver,
        type_name,
        enum_type_name: previous.is_some_and(|keyword| keyword.eq_ignore_ascii_case("as")),
        module_qualifier,
        property_write: property_write_at(&tokens, index),
        origin: line_start + token.range.start..line_start + token.range.end,
    })
}

fn catalog_description(catalog: &CatalogType) -> String {
    let mut detail = format!("{}.{}", catalog.library, catalog.name);
    for member in &catalog.members {
        detail.push('\n');
        detail.push_str(if member.detail.is_empty() { &member.name } else { &member.detail });
    }
    detail
}

fn reference_definition(source: &str, offset: usize, context: &ModuleContext) -> Option<String> {
    let lookup = definition_use(source, offset)?;
    let symbols = project_symbols(source, offset, &context.project, context.me);
    if lookup.type_name {
        let name = if let Some(receiver) = &lookup.receiver {
            format!("{}.{}", receiver.explicit_name()?.to_lowercase(), lookup.name)
        } else {
            lookup.name
        };
        if record_declaration(&name, context, &symbols).is_some() || project_class(context, &name) {
            return None;
        }
        if source_enum(&name, context, &symbols).is_some() {
            return None;
        }
        if let Some(catalog) = reference_type(context, &name) {
            return Some(catalog_description(catalog));
        }
        let ReceiverType::Host(kind) = bind_receiver_type(ReceiverType::Class(name), context, &symbols) else {
            return None;
        };
        let heading = format!("{kind:?}");
        return Some(members(kind).iter().fold(heading, |mut detail, member| {
            detail.push('\n');
            detail.push_str(&host_member_signature(member));
            detail
        }));
    }
    let Some(receiver) = lookup.receiver else {
        let name = &lookup.name;
        if symbols.declaration(name).is_some()
            || symbols.procedures.contains_key(name)
            || project_module(context, name).is_some()
            || context.project.iter().any(|module| module.kind == ModuleKind::Standard
                && module.public.contains_key(name))
            || source_enum(name, context, &symbols).is_some()
            || source_enum_constant(name, context, &symbols).is_some()
        {
            return None;
        }
        if lookup.module_qualifier && context.references.iter().any(|catalog|
            catalog.library.eq_ignore_ascii_case(name) || (catalog.enumeration && catalog.name.eq_ignore_ascii_case(name)))
        {
            if let Some(catalog) = reference_type(context, name).filter(|catalog| catalog.enumeration) {
                return Some(catalog_description(catalog));
            }
            // A library qualifier opens its inspected types in project order.
            // Do not activate COM or combine two versions of the library.
            let mut entries = context.references.iter()
                .filter(|catalog| catalog.library.eq_ignore_ascii_case(name));
            let first = entries.next()?;
            let mut description = format!("{}\n{}", first.library, first.name);
            for catalog in entries.filter(|item| item.library_id == first.library_id && item.priority == first.priority) {
                description.push('\n');
                description.push_str(&catalog.name);
            }
            return Some(description);
        }
        if matches!(name.as_str(), "workbooks" | "activeworkbook" | "activewindow" | "windows"
            | "activecell" | "activesheet" | "worksheetfunction" | "selection" | "addins")
            && !context.controls.contains_key(name)
        {
            let member = members(Kind::Application).iter().find(|item| item.name.eq_ignore_ascii_case(name))?;
            return Some(format!("Application.{}", host_member_signature(member)));
        }
        // Use the same first-match rule as reference_binding_snapshot.
        return context.references.iter()
            .find(|catalog| catalog.enumeration && catalog.members.iter()
                .any(|member| member.enum_value.is_some() && member.name.eq_ignore_ascii_case(name)))
            .and_then(|catalog| catalog.member_detail(name));
    };
    if let Some(catalogs) = enum_scope(&receiver, &symbols, context) {
        return catalogs
            .into_iter()
            .find_map(|catalog| catalog.member_detail(&lookup.name));
    }
    match receiver.resolve(&source[..lookup.origin.start], &symbols, context)? {
        ReceiverType::Registered(result) => registered_return(context, &result)?.member_detail(&lookup.name),
        ReceiverType::Host(kind) => {
            if let Some(member) = members(kind).iter().find(|member| member.name.eq_ignore_ascii_case(&lookup.name)) {
                let owner = if matches!(kind, Kind::IXMLDOMAttribute | Kind::IXMLDOMText | Kind::IXMLDOMCharacterData | Kind::IXMLDOMProcessingInstruction)
                    && members(Kind::IXMLDOMNode).iter().any(|base| base.name == member.name)
                {
                    Kind::IXMLDOMNode
                } else {
                    kind
                };
                return Some(format!("{owner:?}.{}", host_member_signature(member)));
            }
            if kind == Kind::WorksheetFunction {
                let &(name, formula, result) = crate::vba_host::worksheet_function_catalog::METHODS.iter()
                    .find(|(name, ..)| name.eq_ignore_ascii_case(&lookup.name))?;
                let signature = crate::vba_host::worksheet_function_catalog::method_signature(formula, result)?;
                return Some(format!("WorksheetFunction.{name}{signature}"));
            }
            None
        }
        _ => None,
    }
}

fn host_member_signature(member: &Member) -> String {
    if !member.detail.is_empty() {
        return if member.detail.starts_with('(') {
            format!("{}{}", member.name, member.detail)
        } else {
            format!("{} As {}", member.name, member.detail)
        };
    }
    member.result.map_or_else(|| member.name.into(), |result| format!("{} As {result:?}", member.name))
}

fn label_token(token: &Token<'_>) -> Option<String> {
    match token.kind {
        TokenKind::Word(name) => Some(name.to_lowercase()),
        TokenKind::Number(number) => {
            let digits = number.strip_suffix(['%', '&', '^']).unwrap_or(number);
            if !digits.bytes().all(|digit| digit.is_ascii_digit()) {
                return None;
            }
            digits.parse::<i32>().ok().map(|number| number.to_string())
        }
        _ => None,
    }
}

fn branch_label_at(source: &str, offset: usize) -> Option<(String, Range<usize>)> {
    let (start, line) = logical_line_at(source, offset)?;
    let tokens = tokenize(line).ok()?;
    let index = tokens.iter().position(|token| {
        (start + token.range.start..=start + token.range.end).contains(&offset)
            && label_token(token).is_some()
    })?;
    let operand = &tokens[index];
    let name = label_token(operand)?;
    let (resume, on_error) = branch_target(&tokens[..index])?;
    if (resume && name == "next") || (on_error && name == "0") {
        return None;
    }
    Some((name, start + operand.range.start..start + operand.range.end))
}

fn branch_target(prefix: &[Token<'_>]) -> Option<(bool, bool)> {
    let statement = prefix.rsplit(|token| token.kind == TokenKind::Punctuation(':')
        || token.kind == TokenKind::EndLine).next()?;
    let branch = statement.iter().rposition(|token| {
        ["GoTo", "GoSub", "Resume"].iter().any(|keyword| is_word(token, keyword))
    })?;
    if branch > 0 && statement[branch - 1].kind == TokenKind::Punctuation('.') {
        return None;
    }
    let operator = &statement[branch];
    let args = &statement[branch + 1..];
    let on = statement[..branch].iter().rposition(|token| is_word(token, "On"));
    let on_error = on.is_some_and(|on| statement.get(on + 1).is_some_and(|token| is_word(token, "Error")));
    let resume = is_word(operator, "Resume");
    if !args.is_empty()
        && (on.is_none() || on_error || resume
            || !args.chunks(2).all(|pair| matches!(pair, [label, comma]
                if label_token(label).is_some() && comma.kind == TokenKind::Punctuation(','))))
    {
        return None;
    }
    Some((resume, on_error))
}

fn declaration_label(line: &str) -> Option<Token<'_>> {
    let tokens = tokenize(line).ok()?;
    if ibis_vba::line_label_prefix(&tokens) == 0 {
        return None;
    }
    tokens.into_iter().next().filter(|token| label_token(token).is_some())
}

fn branch_label_definition(source: &str, body: Range<usize>, name: &str) -> Option<Range<usize>> {
    let scoped = source.get(body.clone())?;
    let mut declarations = logical_lines(scoped).filter_map(|(start, line)| {
        let target = declaration_label(line)?;
        (label_token(&target)?.as_str() == name).then_some(
            body.start + start + target.range.start..body.start + start + target.range.end,
        )
    });
    let first = declarations.next()?;
    declarations.next().is_none().then_some(first)
}

fn to_lsp(rope: &ropey::Rope, range: &Range<usize>) -> lsp_types::Range {
    lsp_types::Range::new(
        rope.offset_to_position(range.start),
        rope.offset_to_position(range.end),
    )
}

// Only a statically known macro argument is navigable. Key sequences,
// menu captions and time expressions may contain the same text.
fn callback_literal(source: &str, offset: usize) -> Option<(Range<usize>, String, &'static str)> {
    use TokenKind::{Punctuation, Text, Word};
    let (start, line) = logical_line_at(source, offset)?;
    let tokens = tokenize(line).ok()?;
    let index = tokens.iter().position(|token| matches!(token.kind, Text(_))
        && (start + token.range.start..start + token.range.end).contains(&offset))?;
    let (run, method, position) = tokens[..index].iter().enumerate().rev().find_map(|(i, t)| {
        let Word(word) = t.kind else { return None };
        ["run", "ontime", "onkey", "onundo", "onrepeat"].into_iter()
            .find(|key| word.eq_ignore_ascii_case(key))
            .map(|method| (i, method, usize::from(method != "run")))
    })?;
    let qualified = match tokens.get(run.wrapping_sub(1)).map(|t| &t.kind) {
        Some(Punctuation('.')) => {
            if run < 2 || !matches!(&tokens[run - 2].kind, Word(w) if w.eq_ignore_ascii_case("application"))
                || run >= 3 && matches!(tokens[run - 3].kind, Punctuation('.' | '!'))
            {
                return None;
            }
            true
        }
        Some(Punctuation('!')) => return None,
        _ => false,
    };
    let mut from = run + 1 + usize::from(matches!(tokens[run + 1].kind, Punctuation('(')));
    let mut depth = 0;
    let mut argument = 0;
    let mut end = from;
    while let Some(token) = tokens.get(end) {
        match token.kind {
            Punctuation('(') => depth += 1,
            Punctuation(')') if depth > 0 => depth -= 1,
            Punctuation(',') if depth == 0 && end < index => {
                argument += 1;
                from = end + 1;
            }
            Punctuation(',') if depth == 0 => break,
            TokenKind::EndLine | TokenKind::EndFile | Punctuation(')' | ':') => break,
            _ => {}
        }
        end += 1;
    }
    if !(from..end).contains(&index) || depth != 0 { return None; }
    if let Word(key) = tokens[from].kind
        && matches!(tokens.get(from + 1)?.kind, TokenKind::Operator(":="))
    {
        if method == "run" || !key.eq_ignore_ascii_case("procedure") { return None; }
        from += 2;
    } else if argument != position {
        return None;
    }
    let mut constants = FormConstants::default();
    if tokens[from..end].iter().any(|t| matches!(t.kind, Word(_)))
        && let Some((body, _, module_constants)) = procedure_receivers(source, offset)
    {
        constants = module_constants;
        let body_start = body.start;
        let input = tokenize(&source[body]).ok()?;
        let separators = |token: &ibis_vba::Token<'_>| matches!(
            token.kind, TokenKind::EndLine | TokenKind::EndFile | Punctuation(':')
        );
        for statement in input.split(separators) {
            let kinds: Vec<_> = statement.iter().map(|t| t.kind.clone()).collect();
            constants.record(&kinds);
        }
        let call = start + tokens[run].range.start;
        for statement in input.split_inclusive(separators) {
            let Some((last, rest)) = statement.split_last() else { continue };
            if body_start + last.range.start >= call { break; }
            let kinds: Vec<_> = rest.iter().map(|t| t.kind.clone()).collect();
            constants.advance(&kinds);
        }
    }
    let parts = tokens[from..end].iter().map(|t| t.kind.clone()).collect::<Vec<_>>();
    let name = constants.constant_text(&parts)?;
    let origin = start + tokens[from].range.start..start + tokens[end - 1].range.end;
    if name.contains('!') {
        return None;
    }
    Some((origin, name.to_lowercase(), if qualified { "application" } else { method }))
}

fn definition_link(
    source: &ropey::Rope,
    offset: usize,
    context: &ModuleContext,
) -> Option<lsp_types::LocationLink> {
    let text = source.to_string();
    if let Some((name, origin)) = branch_label_at(&text, offset) {
        let body = procedure_body_at(&text, offset)?;
        let target = to_lsp(source, &branch_label_definition(&text, body, &name)?);
        return Some(lsp_types::LocationLink {
            origin_selection_range: Some(to_lsp(source, &origin)),
            target_uri: "vba://current-module".parse().ok()?,
            target_range: target,
            target_selection_range: target,
        });
    }
    let literal = callback_literal(&text, offset);
    let symbols = project_symbols(&text, offset, &context.project, context.me);
    let current = |symbol: &Symbol| {
        (
            "vba://current-module".to_owned(),
            to_lsp(source, &symbol.range),
        )
    };
    let external = |module: &ProjectDefinitions, symbol: &Symbol| {
        (
            format!("vba://project-module/{}", module.module),
            to_lsp(&module.source, &symbol.range),
        )
    };
    if let Some((origin, name, receiver)) = literal {
        if symbols.declaration(receiver).is_some() || symbols.procedures.contains_key(receiver) {
            return None;
        }
        let (owner, member) = name.split_once('.').map_or((None, name.as_str()), |(m, p)| (Some(m), p));
        let (uri, target) = if owner.is_none_or(|key| context.module_name.as_deref().is_some_and(|n| n.eq_ignore_ascii_case(key)))
            && let Some(symbol) = symbols.procedures.get(member).filter(|s| !s.property && !s.external)
        {
            current(symbol)
        } else {
            let candidates = context.project.iter().filter(|m| m.kind == ModuleKind::Standard
                && owner.is_none_or(|key| m.name == key))
                .filter_map(|module| {
                    let symbol = module.public.get(member)?;
                    if symbol.external || symbol.property { return None; }
                    let source = module.source.to_string();
                    callable_procedures(&source).iter().any(|(n, _, public)| *public && n == member)
                        .then_some((module, symbol))
                });
            let (module, symbol) = unique(candidates)?;
            external(module, symbol)
        };
        return Some(lsp_types::LocationLink {
            origin_selection_range: Some(to_lsp(source, &origin)),
            target_uri: uri.parse().ok()?,
            target_range: target,
            target_selection_range: target,
        });
    }
    let lookup = definition_use(&text, offset)?;
    let module_link = |module: &ProjectDefinitions| {
        let line = module.source.to_string().lines().position(|line| {
            let line = line.trim_start();
            !line.trim().is_empty() && !line.to_ascii_lowercase().starts_with("attribute ")
        }).unwrap_or(0) as u32;
        let position = lsp_types::Position::new(line, 0);
        (format!("vba://project-module/{}", module.module), lsp_types::Range::new(position, position))
    };
    let source_link = |symbol: &Symbol, owner: Option<&ProjectDefinitions>| {
        owner.map_or_else(|| current(symbol), |module| external(module, symbol))
    };
    let (uri, target) = if lookup.type_name && lookup.receiver.is_none() {
        if let Some((record, owner)) = record_declaration(&lookup.name, context, &symbols) {
            source_link(&record.symbol, owner)
        } else if lookup.enum_type_name && let Some((enumeration, owner)) = source_enum(&lookup.name, context, &symbols) {
            source_link(&enumeration.symbol, owner)
        } else {
            let module = context.project.iter().find(|module| {
                matches!(module.kind, ModuleKind::Class | ModuleKind::Form) && module.name == lookup.name
            })?;
            module_link(module)
        }
    } else if let Some(receiver) = lookup.receiver {
        if let Some(name) = receiver.explicit_name()
            && (lookup.type_name
                || (!symbols.procedures.contains_key(&name.to_lowercase())
                    && symbols.declaration(&name.to_lowercase()).is_none()))
            && let Some(module) = project_module(context, name)
        {
            let symbol = if lookup.type_name {
                &module.records.get(&lookup.name).filter(|record| record.symbol.public)?.symbol
            } else {
                module.property_writers.definition(&lookup.name, lookup.property_write, module.public.get(&lookup.name))?
            };
            external(module, symbol)
        } else if !lookup.type_name
            && let Some((enumeration, owner)) = source_enum_receiver(&receiver, context, &symbols)
        {
            source_link(enumeration.members.get(&lookup.name)?, owner)
        } else {
            match receiver.resolve(&text[..lookup.origin.start], &symbols, context)? {
                ReceiverType::Me => current(symbols.property_writers.definition(
                    &lookup.name, lookup.property_write,
                    symbols.globals.get(&lookup.name).or_else(|| symbols.procedures.get(&lookup.name)),
                )?),
                ReceiverType::Class(class) => {
                    if context
                        .current_class
                        .as_ref()
                        .or(context.current_form.as_ref())
                        .is_some_and(|name| name.eq_ignore_ascii_case(&class))
                    {
                        let read = class_members(&class, context, &symbols)
                            .find(|member| member.name.eq_ignore_ascii_case(&lookup.name));
                        let member = symbols.property_writers.definition(&lookup.name, lookup.property_write, read)?;
                        current(member)
                    } else {
                        let module = context
                            .project
                            .iter()
                            .find(|module| matches!(module.kind, ModuleKind::Class | ModuleKind::Form) && module.name == class)?;
                        let read = module.public.get(&lookup.name);
                        let member = module.property_writers.definition(&lookup.name, lookup.property_write, read)?;
                        external(module, member)
                    }
                }
                ReceiverType::Record(name) => {
                    let (record, owner) = record_declaration(&name, context, &symbols)?;
                    let field = record.fields.get(&lookup.name)?;
                    owner.map_or_else(|| current(field), |module| external(module, field))
                }
                ReceiverType::Host(_) | ReceiverType::Registered(_) | ReceiverType::Array(_) => {
                    return None;
                }
            }
        }
    } else if let Some(local) = symbols
        .declaration(&lookup.name)
        .or_else(|| symbols.property_writers.definition(
            &lookup.name, lookup.property_write, symbols.procedures.get(&lookup.name),
        ))
    {
        current(local)
    } else if lookup.module_qualifier {
        if let Some(module) = project_module(context, &lookup.name) {
            module_link(module)
        } else {
            let (enumeration, owner) = source_enum(&lookup.name, context, &symbols)?;
            source_link(&enumeration.symbol, owner)
        }
    } else {
        let matches = context
            .project
            .iter()
            .filter(|module| module.kind == ModuleKind::Standard)
            .filter_map(|module| {
                module.property_writers
                    .definition(&lookup.name, lookup.property_write, module.public.get(&lookup.name))
                    .map(|symbol| (module, symbol))
            });
        if let Some((module, member)) = unique(matches) {
            external(module, member)
        } else {
            let (member, owner) = source_enum_constant(&lookup.name, context, &symbols)?;
            source_link(member, owner)
        }
    };
    Some(lsp_types::LocationLink {
        origin_selection_range: Some(to_lsp(source, &lookup.origin)),
        target_uri: uri.parse().ok()?,
        target_range: target,
        target_selection_range: target,
    })
}

impl DefinitionProvider for EditorCompletions {
    fn definitions(
        &self,
        rope: &ropey::Rope,
        offset: usize,
        _: &mut Window,
        cx: &mut App,
    ) -> Task<anyhow::Result<Vec<lsp_types::LocationLink>>> {
        let rope = rope.clone();
        let context = self.context.borrow().clone();
        cx.background_spawn(async move {
            Ok(definition_link(&rope, offset, &context)
                .into_iter()
                .collect())
        })
    }
}

fn hover_at(rope: &ropey::Rope, offset: usize, context: &ModuleContext) -> Option<lsp_types::Hover> {
    let source = rope.to_string();
    let lookup = definition_use(&source, offset)?;
    if !lookup.origin.contains(&offset) {
        return None;
    }
    let signature = hover_declaration(rope, offset, context, &lookup)
        .or_else(|| {
            let reference = reference_definition(&source, offset, context)?;
            Some(if lookup.type_name {
                reference.lines().next()?.to_owned()
            } else {
                reference
            })
        })?;
    Some(vba_hover(rope, &lookup.origin, &signature))
}

fn vba_hover(rope: &ropey::Rope, range: &Range<usize>, content: &str) -> lsp_types::Hover {
    lsp_types::Hover {
        contents: lsp_types::HoverContents::Scalar(lsp_types::MarkedString::LanguageString(
            lsp_types::LanguageString { language: "vba".into(), value: bounded_hover_signature(content) },
        )),
        range: Some(to_lsp(rope, range)),
    }
}

fn hover_declaration(
    rope: &ropey::Rope,
    offset: usize,
    context: &ModuleContext,
    lookup: &DefinitionUse<'_>,
) -> Option<String> {
    let link = definition_link(rope, offset, context)?;
    let module = link
        .target_uri
        .as_str()
        .strip_prefix("vba://project-module/")
        .and_then(|id| id.parse::<usize>().ok())
        .and_then(|id| context.project.iter().find(|module| module.module == id));
    if let Some(module) = module
        && (lookup.module_qualifier || lookup.type_name)
        && lookup.name == module.name
    {
        let kind = match module.kind {
            ModuleKind::Class => "Class",
            ModuleKind::Form => "UserForm",
            ModuleKind::Document if module.document == Some(Kind::Workbook) => "Workbook",
            ModuleKind::Document => "Worksheet",
            ModuleKind::Standard | ModuleKind::Unknown => "Module",
        };
        return Some(format!("{kind} {}", module.spelling));
    }
    let target = module.map_or(rope, |module| &module.source);
    let position = target.position_to_offset(&link.target_selection_range.start);
    let text = target.to_string();
    let (_, declaration) = logical_line_at(&text, position)?;
    let declaration = declaration.trim();
    if declaration.is_empty() {
        return None;
    }
    Some(module.map_or_else(
        || declaration.to_owned(),
        |module| format!("' {}\n{declaration}", module.spelling),
    ))
}

fn bounded_hover_signature(signature: &str) -> String {
    const MAX_BYTES: usize = 640;
    let limit = signature.floor_char_boundary(MAX_BYTES);
    let visible = &signature[..limit];
    let line_limit = visible.match_indices('\n').nth(5).map_or(visible.len(), |(offset, _)| offset);
    if line_limit < signature.len() {
        format!("{}\n…", &visible[..line_limit])
    } else {
        visible.to_owned()
    }
}

impl HoverProvider for EditorCompletions {
    fn hover(
        &self,
        rope: &ropey::Rope,
        offset: usize,
        _: &mut Window,
        cx: &mut App,
    ) -> Task<anyhow::Result<Option<lsp_types::Hover>>> {
        let rope = rope.clone();
        let context = self.context.borrow().clone();
        let paused_hover = self.paused_hover.borrow().upgrade().and_then(|state| {
            state.borrow().value(&rope, offset, context.module_name.as_deref())
        });
        cx.background_spawn(async move { Ok(paused_hover.or_else(|| hover_at(&rope, offset, &context))) })
    }
}

#[cfg(test)]
mod tests {
    use super::{CompletionTextEdit, ModuleContext, RopeExt as _, candidates, items_at};

    #[test]
    fn vba_hover_shows_values_only_for_the_paused_procedure_and_revision() {
        let source = "Sub First()\n    Debug.Print 数量, box.数量, \"数量\"\nEnd Sub\n\nSub Second()\n    Debug.Print 数量\nEnd Sub";
        let rope = ropey::Rope::from_str(source);
        let mut hover = super::PausedHover { visible: true, ..Default::default() };
        hover.remember(Some("Main"), &rope, source.find("Debug.Print").unwrap(), &[
            ibis_vba::TraceLocal {
                name: "数量".into(),
                value: "27".into(),
                watchable: true,
            },
        ]);
        let local = source.find("数量").unwrap();
        let tip = hover.value(&rope, local, Some("main")).unwrap();
        assert_eq!(tip.contents, lsp_types::HoverContents::Scalar(
            lsp_types::MarkedString::LanguageString(lsp_types::LanguageString {
                language: "vba".into(), value: "数量 = 27".into(),
            }),
        ));
        let member = source.find(".数量").unwrap() + 1;
        let string = source.find("\"数量\"").unwrap() + 1;
        for offset in [member, string, source.rfind("数量").unwrap()] {
            assert!(hover.value(&rope, offset, Some("main")).is_none());
        }
        assert!(hover.value(&rope, local, Some("other")).is_none());
        let mut edited = rope.clone();
        edited.insert(0, "' Changed\n");
        assert!(hover.value(&edited, local, Some("main")).is_none());
        hover.visible = false;
        assert!(hover.value(&rope, local, Some("main")).is_none());
        hover.visible = true;
        assert!(hover.value(&rope, local, Some("main")).is_some());
        hover.clear();
        assert!(hover.value(&rope, local, Some("main")).is_none());
    }

    #[test]
    fn vba_hover_shows_live_declarations_and_typed_excel_signatures() {
        use super::{EditorCompletions, Module, ModuleKind};
        use lsp_types::{HoverContents, MarkedString};

        let make_module = |name: &str, source: &str, draft: Option<&str>| Module {
            name: name.into(),
            kind: ModuleKind::Standard,
            source: source.into(),
            draft: draft.map(str::to_owned),
            code_page: 1252,
            compiler_constants: Default::default(),
            design: None,
            form_objects: None,
            read_only: false,
        };
        let project = [
            make_module("Current", "", None),
            make_module(
                "Helpers",
                "Public Function Rate() As Integer\nEnd Function",
                Some("Public Function Rate(ByVal quota As Long) As Double\nEnd Function\nPrivate Sub Hidden()\nEnd Sub"),
            ),
        ];
        let provider = EditorCompletions::default();
        provider.set_project(&project, 0, None);
        let text = r#"
Sub Check()
    Dim data As Excel.Range
    Dim 数量 As Long
    Debug.Print Helpers.Rate(数量), data.FormulaLocal
    Debug.Print "FormulaLocal", data.UnknownProperty
    Helpers.Hidden
    ' Helpers.Rate
End Sub
"#;
        let rope = ropey::Rope::from_str(text);
        let context = provider.context.borrow();
        let hover = |search: &str, token: &str| {
            let start = text.find(search).unwrap() + search.find(token).unwrap();
            let hint = super::hover_at(&rope, start, &context)?;
            let expected = super::to_lsp(&rope, &(start..start + token.len()));
            assert_eq!(hint.range, Some(expected));
            match hint.contents {
                HoverContents::Scalar(MarkedString::LanguageString(code)) => Some(code.value),
                _ => panic!("expected a VBA signature"),
            }
        };
        assert_eq!(hover("Helpers.Rate(数量)", "Rate").as_deref(), Some(
            "' Helpers\nPublic Function Rate(ByVal quota As Long) As Double"
        ));
        assert_eq!(hover("Rate(数量)", "数量").as_deref(), Some("Dim 数量 As Long"));
        assert_eq!(hover("data.FormulaLocal", "FormulaLocal").as_deref(), Some("Range.FormulaLocal As Variant"));
        assert_eq!(hover("    ' Helpers.Rate", "Rate"), None);
        assert_eq!(hover("\"FormulaLocal\"", "FormulaLocal"), None);
        assert_eq!(hover("data.UnknownProperty", "UnknownProperty"), None);
        assert_eq!(hover("Helpers.Hidden", "Hidden"), None);
        assert!(super::bounded_hover_signature(&"日".repeat(640)).ends_with('…'));
    }

    #[test]
    fn record_completion_and_definition_resolve_nested_array_fields() {
        let declarations = "Private Type Item\n    Amount As Long\nEnd Type\nPrivate Type Report\n    Items(1 To 2) As Item\nEnd Type\nSub Test()\n    Dim sales As Report\n";
        let text = format!("{declarations}    Debug.Print sales.Items(1).Am");
        let context = ModuleContext::default();
        let rope = ropey::Rope::from_str(&text);
        let items = items_at(&rope, text.len(), &context).unwrap().1;
        assert_eq!(items.into_iter().map(|item| item.label).collect::<Vec<_>>(), ["Amount"]);
        let text = format!("{declarations}    Debug.Print sales.Items(1).Amount\nEnd Sub");
        let rope = ropey::Rope::from_str(&text);
        let offset = text.rfind("Amount").unwrap();
        let link = super::definition_link(&rope, offset + 1, &context).unwrap();
        assert_eq!(link.target_uri.as_str(), "vba://current-module");
        assert_eq!(link.target_range.start.line, 1);
    }

    #[test]
    fn vba_sql_completion_uses_the_imported_schema_across_module_switches() {
        let editor = super::EditorCompletions::default();
        let sql = "CREATE TABLE [sales].[Orders] ([price] decimal(9,2));\nGO\nCREATE TABLE [audit].[Orders] ([actor] text)";
        let catalog = super::super::embedded_sql::imported_table_schema(sql);
        assert_eq!(catalog.len(), 2);
        editor.set_external_sql_schema(catalog);
        let book = ibis_formats::blank(ibis_formats::Kind::Workbook);
        editor.set_workbook_schema(&book, book.slides[0].id);
        let inspect = |query: &str, field: &str| {
            let source = format!("q = \"SELECT o. FROM {query} AS o\"");
            let caret = source.find("o.").unwrap() + 2;
            let rope = ropey::Rope::from_str(&source);
            items_at(&rope, caret, &editor.context.borrow()).is_some_and(|(_, items)| {
                items.iter().any(|item| item.label.eq_ignore_ascii_case(field))
            })
        };
        assert!(inspect("sales.Orders", "price"));
        assert!(!inspect("sales.Orders", "actor"));
        assert!(inspect("audit.Orders", "actor"));
        editor.set_external_sql_schema(Default::default());
        assert!(!inspect("sales.Orders", "price"));
    }

    #[test]
    fn vba_table_index_completion_respects_workbook_scope_and_escapes_captions() {
        let mut context = ModuleContext::default();
        context.active_sheet_tables = std::sync::Arc::new(std::collections::BTreeMap::from([
            ("orders".into(), ("Orders".into(), vec!["Unit \"Price\"".into(), "Quantity".into()])),
        ]));
        let text = r#"v = ActiveSheet.ListObjects("Orders").ListColumns("unrelated")"#;
        let start = text.find("unrelated").unwrap();
        let (at, items) = items_at(&ropey::Rope::from_str(text), start + 2, &context).unwrap();
        assert_eq!(at, start);
        assert_eq!(items.len(), 1);
        let Some(CompletionTextEdit::Edit(edit)) = &items[0].text_edit else { panic!() };
        assert_eq!(edit.new_text, r#"Unit ""Price"""#);
        assert_eq!(edit.range.end.character as usize, start + "unrelated".len());
        let escaped = text.replace("unrelated", r#"unit ""Cost"""#);
        let (_, items) = items_at(&ropey::Rope::from_str(&escaped), start + 2, &context).unwrap();
        let Some(CompletionTextEdit::Edit(edit)) = &items[0].text_edit else { panic!() };
        assert_eq!(edit.range.end.character as usize, escaped.len() - 2);
        let prefix = r#"Set t = ActiveSheet.ListObjects("or"#;
        assert_eq!(items_at(&ropey::Rope::from_str(prefix), prefix.len(), &context).unwrap().1[0].label, "Orders");
        for line in [
            r#"' ActiveSheet.ListObjects("or"#,
            r#"Set t = other.ActiveSheet.ListObjects("or"#,
            r#"Set c = ActiveSheet.ListObjects("Missing").ListColumns("u"#,
        ] {
            assert!(super::table_index_edits(line, line.len(), &context).is_none());
        }
    }

    #[test]
    fn vba_sql_completion_refreshes_the_current_workbook_table_schema() {
        use ibis_doc_model::{CellRange, Command, Document, SheetCommand, sheet::SheetTable};

        let mut workbook = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = workbook.presentation().slides[0].id;
        let completions = super::EditorCompletions::default();
        let draft = "query = \"SELECT o.pr FROM Orders AS o\"";
        let caret = draft.find(".pr").unwrap() + ".pr".len();
        let rope = ropey::Rope::from_str(draft);
        for column in ["ProductCode", "Price"] {
            workbook
                .execute(vec![Command::Sheet(SheetCommand::SetTable {
                    sheet,
                    index: 0,
                    table: Some(SheetTable {
                        object_name: None,
                        name: "Orders".into(),
                        range: CellRange {
                            first_row: 0,
                            first_column: 0,
                            last_row: 1,
                            last_column: 0,
                        },
                        header_rows: 1,
                        totals_rows: 0,
                        columns: vec![column.into()],
                        style: None,
                        filter: None,
                        totals: Vec::new(),
                    }),
                    cells: Vec::new(),
                })])
                .unwrap();
            let other = ibis_formats::blank(ibis_formats::Kind::Workbook);
            let mut two_sheets = workbook.presentation().clone();
            let mut inactive = other.slides[0].clone();
            inactive.id = ibis_doc_model::SlideId(sheet.0 + 1);
            let second = inactive.id;
            two_sheets.slides.push(inactive);
            let code = r#"Set t = ActiveSheet.ListObjects("Or"#;
            completions.set_workbook_schema(&two_sheets, sheet);
            assert!(super::table_index_edits(code, code.len(), &completions.context.borrow()).is_some());
            completions.set_workbook_schema(&two_sheets, second);
            assert!(super::table_index_edits(code, code.len(), &completions.context.borrow()).is_none());
            let (_, suggestions) = items_at(&rope, caret, &completions.context.borrow()).unwrap();
            assert_eq!(suggestions.len(), 1);
            assert_eq!(suggestions[0].label, column);
        }
    }

    #[test]
    fn sql_completion_replaces_the_whole_keyword_at_the_cursor() {
        let source = "sql = \"SELECT * FROM orders WHERE\"";
        let rope = ropey::Rope::from_str(source);
        let keyword = source.find("WHERE").unwrap();
        let (start, items) = items_at(&rope, keyword + 2, &ModuleContext::default()).unwrap();
        let item = items.iter().find(|item| item.label == "WHERE").unwrap();
        let Some(CompletionTextEdit::Edit(edit)) = &item.text_edit else {
            panic!("SQL completion is missing its text edit");
        };
        assert_eq!(start, keyword);
        assert_eq!(
            edit.range,
            lsp_types::Range::new(
                rope.offset_to_position(keyword),
                rope.offset_to_position(keyword + "WHERE".len()),
            ),
        );
    }

    fn labels(source: &str) -> Vec<String> {
        candidates(source, source.len(), &ModuleContext::default())
            .map_or_else(Vec::new, |(_, results)| {
                results.into_iter().map(|(name, _, _)| name).collect()
            })
    }

    #[test]
    fn vba_dynamic_controls_complete_by_literal_progid_without_activation() {
        let context = ModuleContext { me: Some(super::Kind::Form), ..Default::default() };
        let labels = |source: &str| {
            items_at(&ropey::Rope::from_str(source), source.len(), &context)
                .map_or_else(Vec::new, |(_, items)| items.into_iter().map(|item| item.label).collect())
        };
        let prefix = "Sub Build()\nDim ctl As Object\nSet ctl = ";
        for (rhs, query, expected) in [
            ("Me.Controls.Add(\"RefEdit.Ctrl\", \"Picker\")", "ControlS", "ControlSource"),
            ("Controls.Add(\"Forms.ScrollBar.1\")", "LargeC", "LargeChange"),
            ("Me.Controls.Add(\"MSForms.MultiPage.1\")", "Pag", "Pages"),
        ] {
            let source = format!("{prefix}{rhs}\nctl.{query}");
            assert_eq!(labels(&source), [expected], "{rhs}");
        }
        for rhs in ["Controls.Add(\"Forms.SpinButton.1\")", "Controls.Add(\"Custom.ScrollBar.1\")",
                    "Controls.Add(\"Forms.ScrollBar.1\" & suffix)", "Controls.Add(id)"] {
            assert!(labels(&format!("{prefix}{rhs}\nctl.LargeC")).is_empty());
        }
    }

    #[test]
    fn completes_form_control_keys_after_explicit_and_with_bang() {
        use super::Kind;

        let context = ModuleContext {
            me: Some(Kind::Form),
            controls: [
                ("confirm".into(), ("Confirm".into(), Kind::CommandButton)),
                ("count".into(), ("Count".into(), Kind::TextBox)),
                ("container".into(), ("Container".into(), Kind::TextBox)),
                ("入力欄".into(), ("入力欄".into(), Kind::TextBox)),
            ]
            .into(),
            form_control_keys: ["confirm".into(), "count".into(), "入力欄".into()].into(),
            ..Default::default()
        };
        let labels = |source: &str| {
            items_at(&ropey::Rope::from_str(source), source.len(), &context)
                .map_or_else(Vec::new, |(_, items)| {
                    items.into_iter().map(|item| item.label).collect()
                })
        };
        assert_eq!(labels("Debug.Print Me!"), ["Confirm", "Count", "入力欄"]);
        assert_eq!(labels("Debug.Print Me.Controls!Co"), ["Confirm", "Count"]);
        assert_eq!(labels("Debug.Print Me.Controls! _\n    Co"), ["Confirm", "Count"]);
        assert_eq!(labels("With Me: Debug.Print !Co"), ["Confirm", "Count"]);
        assert_eq!(
            labels("With Me.Controls: Debug.Print !Co"),
            ["Confirm", "Count"]
        );
        assert_eq!(
            labels("With Me: With .Controls: Debug.Print !Co"),
            ["Confirm", "Count"]
        );
        assert_eq!(
            labels("With Me\n    With ActiveSheet\n    End With\n    Debug.Print !入"),
            ["入力欄"]
        );
        assert_eq!(labels("Debug.Print Me!Confirm.Cap"), ["Caption"]);
        assert_eq!(labels("Debug.Print Me![Confirm].Cap"), ["Caption"]);
        assert_eq!(labels("Debug.Print Me.Controls![Confirm].Cap"), ["Caption"]);
        assert_eq!(labels("Me!Count.SetF"), ["SetFocus"]);
        assert_eq!(labels("Debug.Print ActiveC"), ["ActiveControl"]);
        assert_eq!(labels("Debug.Print Me.ActiveControl.Na"), ["Name"]);
        assert_eq!(
            labels("Sub Test()\nDim container As MSForms.Frame\ncontainer.SetF"),
            ["SetFocus"]
        );
        assert_eq!(
            labels("With Me.Controls: Debug.Print !Confirm.Cap"),
            ["Caption"]
        );
        assert_eq!(labels("With Me\n    Debug.Print !Confirm.Cap"), ["Caption"]);
        assert_eq!(labels("With Me!Confirm\n    Debug.Print .Cap"), ["Caption"]);
        assert_eq!(
            labels("With Me: With !Confirm: Debug.Print .Cap"),
            ["Caption"]
        );
        assert!(labels("Debug.Print ActiveSheet!Confirm.Cap").is_empty());
        assert!(labels("Debug.Print Me!Container.Tex").is_empty());
        assert!(labels("Debug.Print Container.Controls!Co").is_empty());
        assert!(labels("Debug.Print Me.Controls(1)!Co").is_empty());
        assert!(labels("Debug.Print ActiveSheet!Co").is_empty());
        assert!(labels("With ActiveSheet\n    Debug.Print !Co").is_empty());
        assert!(
            labels("Sub Test()\nDim other As UserForm\nWith other\nDebug.Print !Co").is_empty()
        );
        assert!(labels("' Me!Co").is_empty());
        assert!(labels("Debug.Print \"Me!Co").is_empty());

        let source = "Debug.Print Me!Confirma";
        let rope = ropey::Rope::from_str(source);
        let key = source.find("Confirma").unwrap();
        let (start, items) = items_at(&rope, key + 3, &context).unwrap();
        assert_eq!(start, key);
        assert_eq!(items.len(), 1);
        assert_eq!(items[0].kind, Some(lsp_types::CompletionItemKind::FIELD));
        let Some(CompletionTextEdit::Edit(edit)) = &items[0].text_edit else {
            panic!("UserForm control completion is missing its text edit");
        };
        assert_eq!(edit.new_text, "Confirm");
        assert_eq!(
            edit.range,
            lsp_types::Range::new(
                rope.offset_to_position(key),
                rope.offset_to_position(source.len()),
            )
        );
    }

    #[test]
    fn completes_financial_signatures_and_range_autofill() {
        for source in ["Debug.Print Pm", "Debug.Print VBA.Pm"] {
            let (_, items) = candidates(source, source.len(), &ModuleContext::default()).unwrap();
            assert_eq!(
                items,
                [(
                    "Pmt".to_owned(),
                    "(Rate, NPer, PV, [FV], [Due]) As Double".to_owned(),
                    lsp_types::CompletionItemKind::FUNCTION
                )]
            );
        }
        assert_eq!(
            labels("Range(\"A1:A2\").AutoF"),
            ["AutoFill", "AutoFilter", "AutoFit"]
        );
        assert_eq!(
            labels("Range(\"A1:E1\").Columns.AutoFi"),
            ["AutoFill", "AutoFilter", "AutoFit"]
        );
        assert_eq!(labels("Debug.Print VBA.NP"), ["NPer", "NPV"]);
        assert_eq!(
            labels("Range(\"A1:A2\").AutoFill Range(\"A1:A5\"), xlGrowth"),
            ["xlGrowthTrend"]
        );
    }

    #[test]
    fn range_insert_indent_completes_its_long_argument_signature() {
        let source = "Range(\"A1\").InsertIn";
        let (_, items) = candidates(source, source.len(), &ModuleContext::default()).unwrap();
        assert_eq!(items.len(), 1);
        assert_eq!(items[0].0, "InsertIndent");
        assert_eq!(items[0].1, "(InsertAmount As Long)");
    }

    #[test]
    fn completes_axis_scale_chart_type_and_defined_name_signatures() {
        for (source, name, detail) in [
            ("ActiveSheet.ChartObjects(1).Chart.Axes(xlValue).ScaleT", "ScaleType", "XlScaleType"),
            ("ActiveSheet.ChartObjects(1).Chart.Axes(xlValue).LogB", "LogBase", "Double"),
            ("Range(\"A1\").ListNa", "ListNames", "() As Variant"),
            ("ActiveSheet.ChartObjects(1).Chart.ChartTy", "ChartType", "XlChartType"),
            ("Range(\"A1\").CreateNa", "CreateNames", "([Top], [Left], [Bottom], [Right]) As Variant"),
        ] {
            let (_, items) = candidates(source, source.len(), &ModuleContext::default()).unwrap();
            assert_eq!(items.len(), 1, "{source}");
            assert_eq!(items[0].0, name);
            assert_eq!(items[0].1, detail);
        }
    }

    #[test]
    fn completes_excel_array_functions_with_typed_receivers() {
        assert_eq!(labels("v = Application.X"), ["Xirr", "XLookup", "XMatch", "Xnpv"]);
        assert_eq!(
            labels("v = Application.WorksheetFunction.Tr"),
            ["Transpose", "Trend", "Trim", "TrimMean"]
        );
        assert_eq!(
            labels("Sub Demo()\nDim wf As Excel.WorksheetFunction\nv = wf.XM"),
            ["XMatch"],
        );
        assert_eq!(
            labels("Application.CalculateF"),
            ["CalculateFull", "CalculateFullRebuild"]
        );
        assert_eq!(labels("v = Application.WorksheetFunction.MM"), ["MMult"]);
    }

    #[test]
    fn completes_worksheet_tab_properties_separately_from_msforms_tabs() {
        assert_eq!(labels("Worksheets(1).Tab.Col"), ["Color", "ColorIndex"]);
        assert_eq!(
            labels("Sub Demo()\nDim heading As Excel.Tab\nheading.Col"),
            ["Color", "ColorIndex"],
        );
        assert_eq!(
            labels("Sub Demo()\nDim heading As MSForms.Tab\nheading.Cap"),
            ["Caption"],
        );
    }

    #[test]
    fn finds_the_runnable_sub_at_the_source_caret() {
        let source = "Option Explicit\u{2028}Private Sub _\r\n 入力()\n Here: Debug.Print 1\n 100 End Sub: Sub Second(): Debug.Print 2: End Sub\n\nFunction Result() As Long\nEnd Function\nSub Draft()\n";
        let at = |part| super::sub_at_offset(source, source.find(part).unwrap());
        assert_eq!(at("Option").as_deref(), None);
        assert_eq!(at("入力").as_deref(), Some("入力"));
        assert_eq!(at("Here:").as_deref(), Some("入力"));
        assert_eq!(at("100 End").as_deref(), Some("入力"));
        assert_eq!(at("Second").as_deref(), Some("Second"));
        assert_eq!(at("Print 2").as_deref(), Some("Second"));
        assert_eq!(at("Result").as_deref(), None);
        assert_eq!(at("\n\nFunction").as_deref(), Some("Second"));
        assert_eq!(at("\nFunction").as_deref(), None);
        assert_eq!(super::sub_at_offset(source, source.len()).as_deref(), Some("Draft"));
    }

    #[test]
    fn outlines_colon_separated_procedures_and_keeps_their_local_scopes_distinct() {
        let source = "Sub First(): Dim cell As Excel.Range: Debug.Print cell.Val: End Sub: Sub Second(): Debug.Print cell.Val: End Sub";
        let first = source.find(".Val").unwrap() + ".Val".len();
        let second = source.rfind(".Val").unwrap() + ".Val".len();
        let rope = ropey::Rope::from_str(source);
        let at = |offset| {
            items_at(&rope, offset, &ModuleContext::default())
                .map(|(_, items)| items.into_iter().map(|item| item.label).collect::<Vec<_>>())
                .unwrap_or_default()
        };
        assert_eq!(at(first), ["Validation", "Value", "Value2"]);
        assert!(at(second).is_empty());
        assert_eq!(
            super::procedure_outline(source),
            [
                ("First".into(), source.find("First").unwrap()),
                ("Second".into(), source.find("Second").unwrap()),
            ]
        );
    }

    #[test]
    fn vba_form_background_completion_resolves_display_options_and_picture_metrics() {
        let form = "Sub Main()\nDim dialog As MSForms.UserForm\nDebug.Print dialog.";
        for (suffix, expected) in [
            ("Picture.Wi", "Width"),
            ("Picture.He", "Height"),
            ("Picture.Ty", "Type"),
            ("PictureA", "PictureAlignment"),
            ("PictureS", "PictureSizeMode"),
            ("PictureT", "PictureTiling"),
        ] {
            assert_eq!(labels(&format!("{form}{suffix}")), [expected]);
        }
    }

    #[test]
    fn completes_picture_metrics_from_typed_images_and_stdole_references() {
        assert_eq!(labels("Sub Main()\nDim img As MSForms.Image\nDebug.Print img.Picture.Wi"), ["Width"]);
        assert_eq!(labels("Sub Main()\nDim pic As stdole.IPictureDisp\nDebug.Print pic.He"), ["Height"]);
    }

    #[test]
    fn completes_array_elements_using_their_declared_object_types() {
        let declaration = "Sub Main(ByRef selections() As Excel.Range)\nDim sheets(1 To 2, 3 To 4) As Excel.Worksheet";
        assert_eq!(
            labels(&format!("{declaration}\nDebug.Print selections(1).Val")),
            ["Validation", "Value", "Value2"]
        );
        assert_eq!(
            labels(&format!("{declaration}\nDebug.Print sheets(2, 3).Cells(1, 1).Val")),
            ["Validation", "Value", "Value2"]
        );
        assert!(labels(&format!("{declaration}\nDebug.Print selections.Val")).is_empty());
        assert!(labels(&format!("{declaration}\nDebug.Print sheets.Cells(1, 1).Val")).is_empty());

        let source = "Sub Main()\nDim groups(2) As Excel.Worksheets\nDebug.Print groups(1).Ite";
        assert_eq!(labels(source), ["Item"]);
    }

    #[test]
    fn completes_types_from_continued_declarations_in_an_incomplete_draft() {
        let source = "Sub Main(ByVal target As _\r\n    Excel.Range)\n' comment ends with _\nDim sheet _\u{2028}    As Excel.Worksheet\nDebug.Print target.Val";
        assert_eq!(labels(source), ["Validation", "Value", "Value2"]);

        let source = source.replace("target.Val", "sheet.Range(\"A1\").Val");
        assert_eq!(labels(&source), ["Validation", "Value", "Value2"]);

        let source = "Function _\n   Target() As _\n   Excel.Range\nEnd Function\nSub Main()\nDebug.Print Target().Val";
        assert_eq!(labels(source), ["Validation", "Value", "Value2"]);
        assert_eq!(super::procedure_outline(source)[0].1, source.find("Target").unwrap());
    }

    #[test]
    fn follows_continued_member_chains_at_the_caret() {
        let source = "Sub Main()\r\nDim data As Excel.Range\r\nDebug.Print data. _\r\n    Val";
        assert_eq!(labels(source), ["Validation", "Value", "Value2"]);
        let source = "Sub Main()\nDim sheet As Excel.Worksheet\nDebug.Print sheet _\u{2028} .Range(\"A1\"). _\n Num";
        assert_eq!(labels(source), ["NumberFormat", "NumberFormatLocal"]);
        let source = "Sub Main()\nDim data As Excel.Range\nDebug.Print data. _\n";
        let items = labels(source);
        assert!(items.contains(&"Address".into()));
        assert!(!items.contains(&"ActiveSheet".into()));
        assert!(labels("Sub Main()\nDebug.Print Range(\"A1\"). _\n  ' Val").is_empty());
    }

    #[test]
    fn vba_procedure_outline_orders_definitions_and_ignores_calls_and_comments() {
        let source = "Private Sub 入力()\u{2028} Call Sort()\u{2029} ' Sub Hidden()\nEnd Sub\n\nPublic Function Sort() As Long\nEnd Function\n";
        let procedures = super::procedure_outline(source);
        assert_eq!(
            procedures,
            [
                ("入力".into(), source.find("入力").unwrap()),
                ("Sort".into(), source.rfind("Sort").unwrap()),
            ]
        );
    }

    #[test]
    fn vba_file_dialog_completion_resolves_office_collections_and_indexed_filters() {
        assert_eq!(labels("Sub Main()\nDebug.Print Application.FileDialog(3).Filters(1).Ex"), ["Extensions"]);
        assert_eq!(labels("Sub Main()\nDim picker As Office.FileDialog\nDebug.Print picker.SelectedItems.Co"), ["Count"]);
        assert_eq!(labels("Sub Main()\nDim picker As FileDialog\nDebug.Print picker.Filters.Item(1).De"), ["Description"]);
    }

    #[test]
    fn vba_cell_characters_completion_resolves_range_and_font() {
        assert_eq!(labels("Sub Main()\nDebug.Print Range(\"A1\").Characters(1,2).Font.Bo"), ["Bold"]);
        assert_eq!(labels("Sub Main()\nDebug.Print Range(\"A1\").Characters.Parent.Val"), ["Validation", "Value", "Value2"]);
    }

    #[test]
    fn completes_members_across_indexed_excel_chains_and_unicode_locals() {
        assert_eq!(
            labels("Sub Test()\nDim 集計 As Excel.Worksheet\nDebug.Print 集計.Range(\"A1\").Val"),
            ["Validation", "Value", "Value2"]
        );
        assert_eq!(
            labels("Sub Test()\nDebug.Print ThisWorkbook.Worksheets(2).Na"),
            ["Name", "Names"]
        );
        assert_eq!(
            labels("Sub Test()\nDebug.Print Application.Names(1).RefersToRange.Val"),
            ["Validation", "Value", "Value2"]
        );
        assert_eq!(
            labels("Sub Test()\nDebug.Print Range(\"A1\").Validation.Fo"),
            ["Formula1", "Formula2"]
        );
        assert_eq!(labels("Sub Test()\nDebug.Print VBA.Tr"), ["Trim"]);
    }

    #[test]
    fn areas_parent_completion_recovers_the_original_range_type() {
        let prefix = "Debug.Print Range(\"C3,A1:B2\").Areas.Parent.Ad";
        assert_eq!(
            labels(prefix),
            ["AddComment", "Address", "AddressLocal", "AdvancedFilter"]
        );
    }

    #[test]
    fn comment_parent_completion_returns_the_annotated_range() {
        assert_eq!(
            labels("Dim note As Excel.Comment\nDebug.Print note.Au"),
            ["Author"]
        );
        assert_eq!(
            labels("Debug.Print Range(\"A1\").AddComment(\"note\").Parent.Val"),
            ["Validation", "Value", "Value2"]
        );
    }

    #[test]
    fn worksheet_comments_complete_collection_and_indexed_members() {
        assert_eq!(
            labels("Debug.Print ActiveSheet.Comments.It"),
            ["Item"]
        );
        assert_eq!(
            labels("Debug.Print ActiveSheet.Comments(2).Au"),
            ["Author"]
        );
        assert_eq!(
            labels("Dim notes As Excel.Comments\nDebug.Print notes.Item(1).Parent.Val"),
            ["Validation", "Value", "Value2"]
        );
    }

    #[test]
    fn range_hyperlinks_complete_typed_metadata_and_anchor_ranges() {
        assert_eq!(
            labels("Debug.Print Range(\"A1\").Hyperlinks(1).Sub"),
            ["SubAddress"]
        );
        assert_eq!(
            labels("Dim links As Excel.Hyperlinks\nDebug.Print links.Item(1).Range.Val"),
            ["Validation", "Value", "Value2"]
        );
        assert_eq!(labels("ActiveSheet.Hyperlinks.Del"), ["Delete"]);
    }

    #[test]
    fn form_parent_completion_follows_statically_known_tab_and_page_owners() {
        for (kind, lookup, result) in [
            ("Page", "item.Parent.Pages.It", "Item"),
            ("Pages", "item.SelectedItem.Parent.Pages.Cou", "Count"),
            ("Tab", "item.Parent.Tabs.It", "Item"),
            ("Tabs", "item.SelectedItem.Parent.Tabs.Cou", "Count"),
            ("Frame", "item.Controls.Item(0).Par", "Parent"),
            ("TextBox", "item.Par", "Parent"),
        ] {
            let source = format!("Dim item As MSForms.{kind}\nDebug.Print {lookup}");
            assert_eq!(labels(&source), [result], "{source}");
        }
    }

    #[test]
    fn msforms_page_and_tab_complete_control_tip_text() {
        for kind in ["Page", "Tab"] {
            let source = format!("Dim item As MSForms.{kind}\nDebug.Print item.ControlTi");
            assert_eq!(labels(&source), ["ControlTipText"]);
            let source = format!("Dim item As MSForms.{kind}\nDebug.Print item.Accel");
            assert_eq!(labels(&source), ["Accelerator"]);
        }
    }

    #[test]
    fn list_objects_complete_table_components_as_range_members() {
        assert_eq!(
            labels("Dim tables As Excel.ListObjects\nDebug.Print tables.Item(1).DataBodyRange.Val"),
            ["Validation", "Value", "Value2"]
        );
        assert_eq!(
            labels("Debug.Print ActiveSheet.ListObjects(\"Sales\").He"),
            ["HeaderRowRange"]
        );
    }

    #[test]
    fn list_parts_complete_collection_index_and_range_members() {
        assert_eq!(
            labels("Debug.Print ActiveSheet.ListObjects(1).ListColumns(\"Price\").Da"),
            ["DataBodyRange"]
        );
        assert_eq!(
            labels("Dim rows As Excel.ListRows\nDebug.Print rows.Item(1).Range.Val"),
            ["Validation", "Value", "Value2"]
        );
    }

    #[test]
    fn vba_worksheet_text_functions_and_date_setting_complete_by_receiver() {
        assert_eq!(
            labels("Debug.Print Application.WorksheetFunction.Uni"),
            ["Unichar", "Unicode"]
        );
        assert_eq!(labels("Debug.Print Application.Subs"), ["Substitute"]);
        assert_eq!(
            labels("Debug.Print Application.WorksheetFunction.Numb"),
            ["NumberValue"]
        );
        assert_eq!(labels("Debug.Print Application.Conve"), ["Convert", "ConvertFormula"]);
        assert_eq!(labels("Debug.Print ThisWorkbook.Date"), ["Date1904"]);
    }

    #[test]
    fn vba_evaluate_completes_for_application_and_worksheet() {
        for source in [
            "Debug.Print Application.Eva",
            "Debug.Print ThisWorkbook.Worksheets(1).Eva",
        ] {
            let (_, items) = candidates(source, source.len(), &ModuleContext::default()).unwrap();
            assert_eq!(
                items,
                [(
                    "Evaluate".to_owned(),
                    "(Name) As Variant".to_owned(),
                    lsp_types::CompletionItemKind::PROPERTY,
                )]
            );
        }
    }

    #[test]
    fn vba_embedded_chart_completion_resolves_worksheet_and_chart_title_chains() {
        assert_eq!(
            labels("ActiveSheet.ChartObjects(1).Chart.ChartTitle.Te"),
            ["Text"]
        );
        assert_eq!(
            labels("Sub Demo()\nDim chartBox As Excel.ChartObject\nchartBox.Wi"),
            ["Width"]
        );
        assert_eq!(labels("ActiveSheet.ChartObjects.It"), ["Item"]);
        assert_eq!(
            labels("ActiveSheet.ChartObjects(1).Chart.Legend.Pos"),
            ["Position"]
        );
        assert_eq!(
            labels("ActiveSheet.ChartObjects(1).Chart.SeriesCollection(2).XVa"),
            ["XValues"]
        );
        assert_eq!(
            labels("ActiveSheet.ChartObjects(1).Chart.Axes(xlCategory).AxisTitle.Ca"),
            ["Caption"]
        );
        assert_eq!(
            labels("ActiveSheet.ChartObjects(1).Chart.Axes(xlValue).TickLabels.Font.Bo"),
            ["Bold"]
        );
        assert!(
            labels("ActiveSheet.ChartObjects(1).Chart.PlotArea.Interior.Co")
                .contains(&"Color".into())
        );
        assert_eq!(
            labels("Sub Demo()\nDim entries As Excel.SeriesCollection\nentries.Item(2).Plot"),
            ["PlotOrder"]
        );
    }

    #[test]
    fn finds_portable_object_model_definitions_and_respects_type_qualifiers() {
        let context = super::ModuleContext::default();
        let lookup = |source: &str, name: &str| {
            super::reference_definition(source, source.rfind(name).unwrap(), &context)
        };
        assert_eq!(
            lookup("Sub Main()\nDim cell As Excel.Range\nDebug.Print cell.Value2", "Value2").as_deref(),
            Some("Range.Value2 As Variant")
        );
        assert_eq!(
            lookup("Sub Main()\nDebug.Print WorksheetFunction.BahtText(21)", "BahtText").as_deref(),
            Some("WorksheetFunction.BahtText(Arg1) As String")
        );
        assert_eq!(
            lookup("Sub Main()\nDebug.Print WorksheetFunction.AccrInt(1, 2, 3, 4, 5, 6)", "AccrInt").as_deref(),
            Some("WorksheetFunction.AccrInt(Arg1, Arg2, Arg3, Arg4, Arg5, Arg6, [Arg7]) As Double")
        );
        assert_eq!(
            lookup(r#"Sub Main()
Dim fs As Scripting.FileSystemObject
Debug.Print fs.GetFile("test.txt").ParentFolder.Name"#, "Name").as_deref(),
            Some("Folder.Name As String")
        );
        assert_eq!(
            lookup("Sub Main()\nDim reader As Scripting.TextStream\nDebug.Print reader.AtEndOfStream", "AtEndOfStream").as_deref(),
            Some("TextStream.AtEndOfStream As Boolean")
        );
        let definition = lookup("Sub Main()\nDim cell As Excel.Range", "Range").unwrap();
        assert!(definition.starts_with("Range\n"));
        assert!(definition.contains("Value2 As Variant"));
        assert!(lookup("Sub Main()\nDim cell As OtherLibrary.Range\nDebug.Print cell.Value2", "Value2").is_none());
    }

    #[test]
    fn completes_project_form_controls_and_form_members_from_standard_modules() {
        use super::super::{inspect_project, writer, form::{FormDesign, NewControl}};
        let bytes = writer::create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[])
            .and_then(writer::append_blank_form).unwrap();
        let mut modules = inspect_project(bytes).unwrap();
        let form = modules.iter_mut().find(|module| module.kind == super::ModuleKind::Form).unwrap();
        let designer = form.design.take().unwrap().unwrap();
        let (bytes, controls) = designer.append_control(&[], NewControl::TextBox).unwrap();
        form.design = Some(FormDesign::read(bytes));
        form.form_objects = Some(controls);
        form.draft = Some("Public Property Get DataCell() As Excel.Range\nEnd Property".into());
        let current = modules.iter().position(|module| module.kind == super::ModuleKind::Standard).unwrap();
        let provider = super::EditorCompletions::default();
        provider.set_module(&modules[current], false);
        provider.set_project(&modules, current, None);
        let suggest = |source: &str| super::candidates(source, source.len(), &provider.context.borrow())
            .map_or_else(Vec::new, |(_, items)| items.into_iter().map(|(label, _, _)| label).collect::<Vec<_>>());
        let factory = "Dim f As Object\nSet f = UserForms.Add(\"UserForm1\")\nf.TextBox1.Tex";
        assert_eq!(suggest(&format!("Sub Main()\n{factory}")), ["Text", "TextAlign", "TextLength"]);
        assert!(suggest(&format!("Sub Main()\nDim UserForms As Object\n{factory}")).is_empty());
        assert!(suggest(&format!("Sub Main()\n{}", factory.replace("\"UserForm1\"", "formName"))).is_empty());
        let computed = factory.replace("\"UserForm1\"", "prefix & (\"Form\" & suffix)");
        assert_eq!(suggest(&format!("Sub Main()\nConst prefix = \"Us\" & \"er\", suffix = \"1\"\n{computed}")),
            ["Text", "TextAlign", "TextLength"]);
        assert!(suggest(&format!("Sub Main()\nConst prefix = \"User\"\n{computed}")).is_empty());
        for expression in [
            "\"UserForm\" & 01", "\"User\" + \"Form1\"", "\"UserForm\" & 7 - 2 * 3",
            "\"User\" + \"Form\" & (2 - 1)", "\"UserForm\" & (3 - 1 - 1)",
        ] {
            let joined = factory.replace("\"UserForm1\"", expression);
            assert_eq!(suggest(&format!("Sub Main()\n{joined}")), ["Text", "TextAlign", "TextLength"]);
        }
        let named = factory.replace("\"UserForm1\"", "NaMe:=\"UserForm\" & &H1");
        assert_eq!(suggest(&format!("Sub Main()\n{named}")), ["Text", "TextAlign", "TextLength"]);
        for malformed in ["Index:=\"UserForm1\"", "Name:=", "Name:=\"UserForm1\", Name:=\"UserForm1\""] {
            let invalid = factory.replace("\"UserForm1\"", malformed);
            assert!(suggest(&format!("Sub Main()\n{invalid}")).is_empty());
        }
        let suffix = factory.replace("\"UserForm1\"", "\"UserForm\" & suffix");
        for declaration in ["Const suffix As Integer = 01", "Const n = 1, suffix = n", "Dim suffix As Long\nsuffix = 1"] {
            assert_eq!(suggest(&format!("Sub Main()\n{declaration}\n{suffix}")), ["Text", "TextAlign", "TextLength"]);
        }
        assert!(suggest(&format!("Sub Main()\nDim suffix As Long\nsuffix = 1\nChange suffix\n{suffix}")).is_empty());
        assert!(suggest(&format!("Private Const suffix = 1\nSub Main(suffix As Long)\n{suffix}")).is_empty());
        let numeric = factory.replace("\"UserForm1\"", "\"UserForm\" + 1");
        assert!(suggest(&format!("Sub Main()\n{numeric}")).is_empty());
        let with_name = factory.replace("\"UserForm1\"", "formName");
        let module_key = "Private Const formName As String = \"UserForm1\"\nSub Main()";
        assert_eq!(suggest(&format!("{module_key}\n{with_name}")), ["Text", "TextAlign", "TextLength"]);
        assert!(suggest(&format!("{module_key}\nDim formName As String\n{with_name}")).is_empty());
        assert!(suggest(&format!("Public Const formName = \"UserForm1\"\nSub Main(formName As String)\n{with_name}")).is_empty());
        let local = "Dim formName As String\nformName = \"User\"\nLet formName = formName & \"Form1\"";
        assert_eq!(suggest(&format!("Sub Main()\n{local}\n{with_name}")), ["Text", "TextAlign", "TextLength"]);
        for change in ["Mutate formName", "If flag Then formName = other", "formName = ReadName()"] {
            assert!(suggest(&format!("Sub Main()\n{local}\n{change}\n{with_name}")).is_empty());
        }
        assert_eq!(suggest(&format!("Sub Main()\nConst FormName As String = \"UserForm1\"\n{with_name}")), ["Text", "TextAlign", "TextLength"]);
        assert!(suggest(&format!("Sub A()\nConst FormName = \"UserForm1\"\nEnd Sub\nSub B()\n{with_name}")).is_empty());
        let alias = "Dim f As Object\nSet f = UserForm1\nf.DataCell.Val";
        assert_eq!(suggest(&format!("Sub Main()\n{alias}")), ["Validation", "Value", "Value2"]);
        assert!(suggest(&format!("Sub Main()\nDim UserForm1 As Object\n{alias}")).is_empty());
        assert_eq!(suggest("Sub Main()\nDim f As New UserFo"), ["UserForm1"]);
        assert_eq!(suggest("Sub Main()\nUserForm1.TextBox1.Tex"), ["Text", "TextAlign", "TextLength"]);
        assert_eq!(suggest("Sub Main()\nDim f As UserForm1\nf.DataCell.Val"), ["Validation", "Value", "Value2"]);
        assert_eq!(suggest("Sub Main()\nDim f As UserForm1\nf.Con"), ["Controls"]);
        assert_eq!(suggest("Sub Main()\nDim f As UserForm1\nf.Scrol"), ["Scroll", "ScrollBars", "ScrollHeight", "ScrollLeft", "ScrollTop", "ScrollWidth"]);
    }

    #[test]
    fn completes_implicit_members_in_nested_with_blocks() {
        let outer = "Sub Test()\nWith Application.Worksheets(1)\n";
        assert_eq!(labels(&format!("{outer}  .Na")), ["Name", "Names"]);
        let inner = format!("{outer}  With .Range( _\n        \"A1\")\n");
        assert_eq!(
            labels(&format!("{inner}    Debug.Print .Val")),
            ["Validation", "Value", "Value2"]
        );
        assert_eq!(
            labels(&format!("{inner}    Set found = .MergeArea.Val")),
            ["Validation", "Value", "Value2"]
        );
        assert_eq!(
            labels(&format!("{inner}  End With: .Na")),
            ["Name", "Names"]
        );
        assert!(labels(&format!("{outer}  With lateBoundObject\n  .Na")).is_empty());
        assert!(labels(&format!("{outer}End With\nEnd Sub\nSub Other()\n  .Na")).is_empty());
        assert!(labels(&format!("{outer}  Debug.Print \".Na")).is_empty());
    }

    #[test]
    fn suppresses_other_procedure_symbols_and_literals() {
        assert!(
            labels("Sub Hidden()\nDim LocalOnly As Long\nEnd Sub\nSub Test()\nLoco").is_empty()
        );
        assert!(labels("Sub Test()\nDebug.Print \"Range.Val").is_empty());
        assert!(labels("Sub Test()\n' Range.Val").is_empty());
    }
    #[test]
    fn completes_typed_results_from_local_and_public_project_members() {
        use super::{EditorCompletions, Module, ModuleKind};
        let local = "Private Function GetCell(ByVal row As Long) As Excel.Range\nEnd Function\nSub Main()\nDebug.Print GetCell(1).Val";
        assert_eq!(labels(local), ["Validation", "Value", "Value2"]);

        let module = |name: &str, source: &str, draft: Option<&str>| Module {
            name: name.into(),
            kind: ModuleKind::Standard,
            source: source.into(),
            draft: draft.map(str::to_owned),
            code_page: 1252,
            compiler_constants: Default::default(),
            design: None,
            form_objects: None,
            read_only: false,
        };
        let provider = EditorCompletions::default();
        let modules = [
            module("MainModule", "", None),
            module(
                "DataAccess",
                "Public Function ActiveRows() As Object\nEnd Function",
                Some(concat!(
                    "Public SavedSheet As Excel.Worksheet\n",
                    "Public Function ActiveRows() As Excel.Range\nEnd Function\n",
                    "Private Function ActiveSecret() As Excel.Range\nEnd Function\n",
                )),
            ),
        ];
        provider.set_project(&modules, 0, None);
        provider.set_module(&modules[0], false);
        let labels = |source: &str| {
            candidates(source, source.len(), &provider.context.borrow())
                .map_or_else(Vec::new, |(_, results)| {
                    results.into_iter().map(|(name, _, _)| name).collect()
                })
        };
        assert_eq!(labels("Debug.Print DataAccess.Act"), ["ActiveRows"]);
        assert_eq!(labels("Debug.Print ActiveR"), ["ActiveRows"]);
        assert_eq!(
            labels("Debug.Print DataAccess.ActiveRows().Val"),
            ["Validation", "Value", "Value2"]
        );
        assert_eq!(labels("Debug.Print ActiveRows().Font.Na"), ["Name"]);
        assert_eq!(
            labels(r#"Debug.Print DataAccess.SavedSheet.Range("A1").Val"#),
            ["Validation", "Value", "Value2"]
        );
        assert!(
            labels("Sub Main()\nDim DataAccess As Variant\nDebug.Print DataAccess.Act").is_empty()
        );
        assert!(labels("Debug.Print DataAccess.ActiveSecret().Val").is_empty());
    }

    #[test]
    fn completes_public_class_members_and_me_across_typed_paths() {
        use super::{EditorCompletions, Module, ModuleKind};
        let module = |name: &str, kind, source: &str| Module {
            name: name.into(),
            kind,
            source: source.into(),
            draft: None,
            code_page: 1252,
            compiler_constants: Default::default(),
            design: None,
            form_objects: None,
            read_only: false,
        };
        let report = r#"
Public Property Get Owner() As Workbook
End Property
Private LabelRange As Excel.Range
Public Function Rows() As Range
End Function
Private Sub Reset()
End Sub
"#;
        let modules = [
            module("Main", ModuleKind::Standard, ""),
            module("Report", ModuleKind::Class, report),
            module("Folder", ModuleKind::Class, "Public ActiveReport As Report"),
        ];
        let provider = EditorCompletions::default();
        provider.set_project(&modules, 0, None);
        provider.set_module(&modules[0], false);
        let labels = |source: &str| {
            candidates(source, source.len(), &provider.context.borrow())
                .map_or_else(Vec::new, |(_, results)| {
                    results.into_iter().map(|(name, _, _)| name).collect()
                })
        };
        let late = "Sub Main()\nDim item As Object, other\nSet item = New Report\nSet other = item\n";
        let typed = "Sub Main(ByVal reportArg As Report)\nDim other As Object\n";
        for expr in ["reportArg", "(reportArg)"] {
            assert_eq!(labels(&format!("{typed}Set other = {expr}\nother.Owner.Works")), ["Worksheets"]);
        }
        assert!(labels(&format!("{typed}Set other = (reportArg) + 1\nother.Own")).is_empty());
        assert_eq!(labels(&format!("{late}other.Owner.Works")), ["Worksheets"]);
        assert!(labels(&format!("{late}Set item = Nothing\nitem.Own")).is_empty());
        assert!(labels(&format!("{late}If flag Then Set other = Nothing\nother.Own")).is_empty());
        assert!(labels(&format!("{late}End Sub\nSub More()\nDim other\nother.Own")).is_empty());
        assert_eq!(
            labels("Sub Run()\nDim item As New Report\nDebug.Print item.R"),
            ["Rows"]
        );
        assert_eq!(
            labels("Sub Run()\nDim item As Folder\nDebug.Print item.ActiveReport.Rows().Val"),
            ["Validation", "Value", "Value2"]
        );
        assert_eq!(
            labels("Sub Run()\nDim item As Report\nDebug.Print item.Owner.Act"),
            ["ActiveSheet"]
        );
        assert!(labels("Debug.Print Report.Row").is_empty());
        assert_eq!(labels("Sub Run()\nDim item As New Rep"), ["Report"]);
        assert_eq!(labels("Sub Run()\nDim item As Fol"), ["Folder"]);
        assert!(labels("Sub Run()\nDim item As New Lon").is_empty());
        let find = |source: &str, token: &str| {
            let offset = source.rfind(token).unwrap() + 1;
            super::definition_link(
                &ropey::Rope::from_str(source),
                offset,
                &provider.context.borrow(),
            )
        };
        let owner = find(
            "Sub Main()\nDim item As Folder\nSet book = item.ActiveReport.Owner",
            "Owner",
        )
        .unwrap();
        assert_eq!(owner.target_uri.as_str(), "vba://project-module/1");
        assert_eq!(owner.target_range.start.line, 1);
        assert!(find("Sub Main()\nDim item As Report\nitem.Reset", "Reset").is_none());

        assert_eq!(labels("Debug.Print VBA.vbG"), ["vbGet"]);
        provider.set_project(&modules, 1, None);
        provider.set_module(&modules[1], false);
        assert_eq!(
            labels(&format!(
                "{report}\nSub Edit()\nDebug.Print Me.LabelRange.Val"
            )),
            ["Validation", "Value", "Value2"]
        );
        assert_eq!(labels(&format!("{report}\nSub Edit()\nMe.Re")), ["Reset"]);
        let reset = find(&format!("{report}\nSub Edit()\nMe.Reset"), "Reset").unwrap();
        assert_eq!(reset.target_uri.as_str(), "vba://current-module");
        assert_eq!(reset.target_range.start.line, 6);
    }

    #[test]
    fn vba_late_bound_completion_tracks_literal_automation_assignments_only_in_scope() {
        let stream = "Sub Main()\nDim buf As Object\nSet buf = CreateObject(\"ADODB.Stream\")\n";
        assert_eq!(labels(&format!("{stream}buf.ReadT")), ["ReadText"]);
        assert!(labels(&format!("{stream}buf.SaveTo")).is_empty());
        let prefix = "Sub Main()\nDim cmd As Object\nSet cmd = CreateObject(\"ADODB.Command.2.8\")\n";
        assert_eq!(labels(&format!("{prefix}cmd.Execute().Fields(0).Val")), ["Value"]);
        assert_eq!(labels(&format!("{prefix}cmd.Parameters(0).Dire")), ["Direction"]);
        assert_eq!(labels(&format!("{prefix}Set cmd = CreateObject(\"Scripting.Dictionary\") : cmd.Exi")), ["Exists"]);
        let chain = format!("{prefix}Dim rs As Object, col As Variant\nSet rs = cmd.Execute(BuildSql(1))\nSet col = rs.Fields(0)\n");
        assert_eq!(labels(&format!("{chain}col.OriginalV")), ["OriginalValue"]);
        assert_eq!(labels(&format!("{chain}Set cmd = Nothing\nrs.RecordC")), ["RecordCount"]);
        assert!(labels(&format!("{chain}Set col = rs.Fields(0) + 1\ncol.OriginalV")).is_empty());
        let xml = "Sub Probe()\nDim doc, nodes\nSet doc = CreateObject(\"MSXML2.DOMDocument.6.0\")\nSet nodes = doc.selectNodes(\"//item\")\n";
        assert_eq!(labels(&format!("{xml}nodes.nextN")), ["nextNode"]);
        assert_eq!(labels(&format!("{xml}nodes(0).nodeN")), ["nodeName"]);
        for transition in [
            "Set cmd = Nothing",
            "Set cmd = CreateObject(provider)",
            "Set cmd = CreateObject(\"Unregistered.Command\")",
            "If flag Then Set cmd = Nothing",
            "End Sub\nSub Other()\nDim cmd As Object",
        ] {
            assert!(labels(&format!("{prefix}{transition}\ncmd.Parame")).is_empty(), "{transition}");
        }
        let typed = prefix.replace("As Object", "As Range");
        assert!(labels(&format!("{typed}cmd.Parame")).is_empty());
        let shadow = format!("Function CreateObject(x)\nEnd Function\n{prefix}cmd.Parame");
        assert!(labels(&shadow).is_empty());
    }

    #[test]
    fn vba_workbooks_global_resolves_collection_items_and_factory_results() {
        let context = super::ModuleContext::default();
        let detail = |s: &str, name: &str| super::reference_definition(s, s.rfind(name).unwrap(), &context);
        assert_eq!(labels("Sub Main()\nWorkbooks.OpenT"), ["OpenText"]);
        for expr in ["Workbooks(1)", "Workbooks.Item(1)", "Workbooks.Add()", "Workbooks.Open(path)"] {
            let src = format!("Sub Main()\nDebug.Print {expr}.Worksheets(1).Range(\"A1\").Value2");
            assert_eq!(detail(&src, "Value2").as_deref(), Some("Range.Value2 As Variant"), "{expr}");
        }
        assert_eq!(detail("Sub Main()\nDebug.Print Workbooks.Count", "Workbooks").as_deref(),
                   Some("Application.Workbooks([Index]) As Object"));
        let local = "Sub Main(ByVal Workbooks As String)\nDebug.Print Workbooks.Count";
        assert!(detail(local, "Workbooks").is_none());
        assert!(detail(local, "Count").is_none());
    }

    #[test]
    fn vba_completion_follows_explicit_excel_receivers_and_inline_factories() {
        let sheet = "Sub Main(ByVal ws As Excel.Worksheet)\nDim area As Object\nSet area = ws.Range(\"A1\")\n";
        assert_eq!(labels(&format!("{sheet}area.MergeAr")), ["MergeArea"]);
        let inline = "Sub Main()\nDim rs As Object\nSet rs = CreateObject(\"ADODB.Connection\").Execute(sql)\n";
        assert_eq!(labels(&format!("{inline}rs.RecordC")), ["RecordCount"]);
        let conflict = "Sub Main()\nDim area As Object, ws As Custom.Worksheet\nSet ws = CreateObject(\"ADODB.Connection\")\nSet area = ws.Execute(sql)\n";
        assert!(labels(&format!("{conflict}area.RecordC")).is_empty());
        assert!(labels(&format!("{sheet}Set area = ws.Range(\"A1\").Value2\narea.MergeAr")).is_empty());
    }

    #[test]
    fn vba_refedit_type_and_event_navigation_use_the_project_library() {
        use super::super::{references, writer};
        let provider = super::EditorCompletions::default();
        let project = writer::create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[]).unwrap();
        let resolve = |source: &str| super::reference_definition(
            source, source.rfind('.').unwrap() + 1, &provider.context.borrow(),
        );
        let path = "Sub Main()\nDim picker As RangeTools.RefEdit\npicker.ControlSource";
        assert!(resolve(path).is_none());
        for version in ["1.3", "1.2"] {
            let bytes = writer::edit_references(project.clone(), &references::Edit::AddRegistered {
                name: "RangeTools".into(),
                libid: format!(r"*\G{{00024517-0000-0000-C000-000000000046}}#{version}#0#C:\Office\REFEDIT.DLL#RefEdit"),
            }).unwrap();
            let classes = references::automation_classes(&bytes);
            provider.set_automation_classes(&classes);
            if version == "1.3" {
                assert!(resolve(path).is_none());
                continue;
            }
            assert!(classes.iter().any(|item| item.name == "RangeTools.RefEdit" && item.program_id.is_empty()));
            assert_eq!(resolve(path).as_deref(), Some("RefEdit.ControlSource As String"));
            assert_eq!(resolve("Sub Main()\nDim r As RefEdit\nr.Text").as_deref(), Some("RefEdit.Text As String"));
            assert!(resolve("Sub Main()\nDim r As RangeTools.RefEdit\nr.MultiLine").is_none());
        }
        provider.set_automation_classes(&[]);
        assert!(resolve(path).is_none());
        assert_eq!(resolve("Sub Main(ByVal cancel As MSForms.ReturnBoolean)\ncancel.Value").as_deref(),
            Some("ReturnBoolean.Value As Boolean"));
    }

    #[test]
    fn vba_ado_navigation_uses_referenced_types_and_indexed_collections() {
        use super::super::{references, writer};
        let project = writer::create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[]).unwrap();
        let bytes = writer::edit_references(project, &references::Edit::AddRegistered {
            name: "Db".into(),
            libid: r"*\G{2A75196C-D9EB-4129-B803-931327F72D5C}#2.8#0#C:\Windows\msado28.tlb#ADO".into(),
        }).unwrap();
        let provider = super::EditorCompletions::default();
        provider.set_automation_classes(&references::automation_classes(&bytes));
        for (path, expected) in [
            ("Execute().Fields(\"Amount\").Value", "Field.Value As Variant"),
            ("Parameters.Item(0).Direction", "Parameter.Direction As ParameterDirectionEnum"),
            ("ActiveConnection.Errors(0).SQLState", "Error.SQLState As String"),
            ("ActiveConnection.Properties.Item(0).Name", "Property.Name As String"),
            ("Execute().Fields.Count", "Fields.Count As Long"),
        ] {
            let source = format!("Sub Main()\nDim cmd As Db.Command\ncmd.{path}");
            let actual = super::reference_definition(
                &source, source.rfind('.').unwrap() + 1, &provider.context.borrow(),
            );
            assert_eq!(actual.as_deref(), Some(expected), "{path}");
        }
    }

    #[test]
    fn vba_xml_reference_binds_document_interfaces_and_child_types_without_activation() {
        use super::super::{references, writer};
        let project = writer::create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[]).unwrap();
        let bytes = writer::edit_references(project, &references::Edit::AddRegistered {
            name: "XmlTools".into(),
            libid: r"*\G{F5078F18-C551-11D3-89B9-0000F81FE221}#6.0#0#C:\Windows\System32\msxml6.dll#Microsoft XML, v6.0".into(),
        }).unwrap();
        let provider = super::EditorCompletions::default();
        let lookup = |path: &str| {
            let source = format!("Sub Main()\nDim doc As XmlTools.IXMLDOMDocument2\ndoc.{path}");
            super::reference_definition(&source, source.rfind('.').unwrap() + 1, &provider.context.borrow())
        };
        assert!(lookup("parseError.reason").is_none());
        let classes = references::automation_classes(&bytes);
        for name in ["IXMLDOMAttribute", "IXMLDOMText", "IXMLDOMCDATASection", "IXMLDOMComment", "IXMLDOMDocumentFragment"] {
            let alias = format!("XmlTools.{name}");
            assert!(classes.iter().any(|class| class.name == alias && class.program_id.is_empty() && class.object_type == name));
        }
        provider.set_automation_classes(&classes);
        for (path, expected) in [
            ("nodeType", "DOMDocument60.nodeType As DOMNodeType"),
            ("createAttribute(\"id\").value", "IXMLDOMAttribute.value As Variant"),
            ("documentElement.getAttributeNode(\"id\").name", "IXMLDOMAttribute.name As String"),
            ("createComment(\"x\").data", "IXMLDOMCharacterData.data As String"),
            ("createTextNode(\"text\").splitText(1).length", "IXMLDOMText.length As Long"),
            ("createCDATASection(\"test\").nodeName", "IXMLDOMNode.nodeName As String"),
            ("createProcessingInstruction(\"probe\", \"alpha\").target", "IXMLDOMProcessingInstruction.target As String"),
            ("createProcessingInstruction(\"probe\", \"alpha\").nodeName", "IXMLDOMNode.nodeName As String"),
            ("cloneNode(True).nodeType", "IXMLDOMNode.nodeType As DOMNodeType"),
            ("parseError.reason", "IXMLDOMParseError.reason As String"),
            ("documentElement.tagName", "IXMLDOMElement.tagName As String"),
            ("documentElement.getAttributeNode(\"id\").nodeName", "IXMLDOMNode.nodeName As String"),
            ("documentElement.setAttributeNode(attr).nodeName", "IXMLDOMNode.nodeName As String"),
            ("documentElement.removeAttributeNode(attr).nodeValue", "IXMLDOMNode.nodeValue As Variant"),
            ("documentElement.attributes.setNamedItem(attr).nodeName", "IXMLDOMNode.nodeName As String"),
            ("documentElement.attributes.getQualifiedItem(\"id\", \"urn:test\").nodeValue", "IXMLDOMNode.nodeValue As Variant"),
            ("documentElement.attributes.getNamedItem(\"id\").nodeValue", "IXMLDOMNode.nodeValue As Variant"),
            ("selectNodes(\"//row\").item(0).nodeName", "IXMLDOMNode.nodeName As String"),
            ("childNodes(0).ownerDocument.parseError.line", "IXMLDOMParseError.line As Long"),
        ] {
            assert_eq!(lookup(path).as_deref(), Some(expected), "{path}");
        }
        assert!(lookup("createComment(\"x\").splitText").is_none());
        assert!(lookup("createAttribute(\"x\").data").is_none());
        assert!(lookup("firstChild.tagName").is_none());
        assert!(lookup("firstChild.getAttributeNode").is_none());
        assert!(lookup("childNodes.getQualifiedItem").is_none());
        assert!(lookup("childNodes.setNamedItem").is_none());
        assert!(lookup("firstChild.removeAttributeNode").is_none());
        provider.set_automation_classes(&[]);
        assert!(lookup("parseError.reason").is_none());
    }

    #[test]
    fn vba_reference_aliases_follow_runtime_classes_and_creation_rights() {
        use super::super::{references, writer};
        let project = writer::create_workbook_project("Sub Main()\nEnd Sub", "ThisWorkbook", &[]).unwrap();
        let bytes = writer::edit_references(project, &references::Edit::AddRegistered {
            name: "Scripts".into(),
            libid: r"*\G{420B2830-E718-11CF-893D-00A0C9054228}#1.0#0#C:\Windows\System32\scrrun.dll#Microsoft Scripting Runtime".into(),
        }).unwrap();
        let provider = super::EditorCompletions::default();
        provider.set_automation_classes(&references::automation_classes(&bytes));
        let labels = |source: &str| {
            super::items_at(&ropey::Rope::from_str(source), source.len(), &provider.context.borrow())
                .map(|(_, items)| items.into_iter().map(|item| item.label).collect::<Vec<_>>())
                .unwrap_or_default()
        };
        assert!(labels("Sub Main()\nDim f As Scripts.Te").contains(&"TextStream".into()));
        assert!(labels("Sub Main()\nDim f As New Scripts.Te").is_empty());
        assert_eq!(labels("Sub Main()\nDim f As New Scripts.Fi"), ["FileSystemObject"]);
        let source = "Sub Main()\nDim f As sCrIpTs.FileSystemObject\nf.GetFolder(\".\").Files.Item(\"a\").DateLastModified";
        assert_eq!(
            super::reference_definition(source, source.rfind("DateLastModified").unwrap(), &provider.context.borrow()).as_deref(),
            Some("File.DateLastModified As Date")
        );
        provider.set_automation_classes(&[]);
        assert!(labels("Sub Main()\nDim f As Scripts.Te").is_empty());
    }

    #[test]
    fn completes_browsed_reference_members_in_recorded_priority_and_preserves_qualifiers() {
        use super::super::references::{CatalogLibraryId, CatalogMember, CatalogType};
        use super::{EditorCompletions, items_at};
        use lsp_types::CompletionItemKind;

        let catalog = |library: &str, name: &str, priority, member: &str| CatalogType {
            library: library.into(),
            library_id: CatalogLibraryId {
                guid: priority as u128,
                major: 1,
                minor: 0,
                lcid: 0,
            },
            name: name.into(),
            priority,
            enumeration: false,
            object_type: true,
            members: vec![CatalogMember {
                name: member.into(),
                detail: "Method (Code As Long) As String".into(),
                kind: CompletionItemKind::METHOD,
                result: None,
                enum_value: None,
            }],
        };
        let provider = EditorCompletions::default();
        provider.add_reference_type(catalog("Second", "Client", 5, "Send"));
        provider.add_reference_type(catalog("First", "Client", 1, "Read"));
        provider.add_reference_type(catalog("First", "Range", 1, "ReadForeign"));
        let suggest = |source: &str| {
            items_at(
                &ropey::Rope::from_str(source),
                source.len(),
                &provider.context.borrow(),
            )
            .map_or_else(Vec::new, |(_, items)| items)
        };
        let qualified = suggest("Sub Check()\nDim obj As sEcOnD.Client\nobj.S");
        assert_eq!(qualified.len(), 1);
        assert_eq!(qualified[0].label, "Send");
        assert_eq!(
            qualified[0].detail.as_deref(),
            Some("Method (Code As Long) As String")
        );
        assert_eq!(qualified[0].kind, Some(CompletionItemKind::METHOD));
        let primary = suggest("Sub Check()\nDim obj As Client\nobj.");
        assert_eq!(
            primary
                .iter()
                .map(|item| item.label.as_str())
                .collect::<Vec<_>>(),
            ["Read"]
        );
        let qualifier = suggest("Sub Check()\nDim obj As SeCOnD.C");
        assert_eq!(qualifier[0].label, "Client");
        assert!(suggest("Sub Check()\nDim obj As Foreign.Range\nobj.Val").is_empty());
        assert_eq!(
            suggest("Sub Check()\nDim obj As First.Range\nobj.Re")[0].label,
            "ReadForeign"
        );
        assert!(
            suggest("Sub Check()\nDim obj As Excel.Range\nobj.Val")
                .iter()
                .any(|item| item.label == "Value")
        );
        provider.context.borrow_mut().current_class = Some("Client".into());
        let project = suggest("Public LocalCode As Long\nSub Check()\nDim obj As Client\nobj.");
        assert_eq!(
            project
                .iter()
                .map(|item| item.label.as_str())
                .collect::<Vec<_>>(),
            ["Check", "LocalCode"],
        );
        assert_eq!(
            suggest("Sub Check()\nDim obj As First.Client\nobj.Re")[0].label,
            "Read",
        );
    }

    #[test]
    fn completes_registered_enum_constants_with_library_priority_and_qualification() {
        use super::super::references::{CatalogLibraryId, CatalogMember, CatalogType};
        use super::{EditorCompletions, items_at};
        use lsp_types::CompletionItemKind;

        let provider = EditorCompletions::default();
        let enum_type = |library: &str, priority, value| CatalogType {
            library: library.into(),
            name: "CompareMethod".into(),
            priority,
            enumeration: true,
            object_type: false,
            library_id: CatalogLibraryId {
                guid: priority as u128,
                major: 1,
                minor: 0,
                lcid: 0,
            },
            members: vec![CatalogMember {
                name: "TextCompare".into(),
                detail: format!("Const As Long = {value}"),
                kind: CompletionItemKind::CONSTANT,
                result: None,
                enum_value: Some(value),
            }],
        };
        provider.add_reference_type(enum_type("Second", 4, 7));
        provider.add_reference_type(enum_type("First", 1, 1));
        let navigate = |source: &str, word: &str| {
            super::reference_definition(source, source.rfind(word).unwrap() + 1, &provider.context.borrow())
        };
        assert_eq!(navigate("Debug.Print TextCompare", "TextCompare").as_deref(),
            Some("First.CompareMethod.TextCompare\nConst As Long = 1"));
        assert_eq!(navigate("Debug.Print Second.TextCompare", "Second").as_deref(),
            Some("Second\nCompareMethod"));
        assert_eq!(navigate("Debug.Print CompareMethod.TextCompare", "CompareMethod").as_deref(),
            Some("First.CompareMethod\nConst As Long = 1"));
        assert!(navigate("Sub Test()\nDim TextCompare As Long\nDebug.Print TextCompare", "TextCompare").is_none());
        assert!(navigate("Sub Test()\nDim Second As Object\nDebug.Print Second.TextCompare", "Second").is_none());
        let complete = |source: &str| {
            items_at(
                &ropey::Rope::from_str(source),
                source.len(),
                &provider.context.borrow(),
            )
            .map_or_else(Vec::new, |(_, items)| items)
        };
        for (source, detail) in [
            ("Debug.Print TextC", "Const As Long = 1"),
            ("Debug.Print CompareMethod.TextC", "Const As Long = 1"),
            ("Debug.Print Second.TextC", "Const As Long = 7"),
            (
                "Debug.Print Second.CompareMethod.TextC",
                "Const As Long = 7",
            ),
        ] {
            let items = complete(source);
            assert_eq!(items.len(), 1, "{source}");
            assert_eq!(items[0].kind, Some(CompletionItemKind::CONSTANT));
            assert_eq!(items[0].detail.as_deref(), Some(detail));
        }
        assert!(complete("Dim e As New First.Com").is_empty());
        assert!(complete("Dim e As First.CompareMethod\nDebug.Print e.").is_empty());
        let local = complete("Sub Test()\nDim TextCompare As Long\nDebug.Print TextC");
        assert_eq!(local[0].kind, Some(CompletionItemKind::VARIABLE));
        assert!(complete("Sub Test()\nDim Second As Long\nDebug.Print Second.TextC").is_empty());
    }

    #[test]
    fn manually_runs_and_compiles_read_only_registered_enum_longs() {
        use super::super::references::{CatalogLibraryId, CatalogMember, CatalogType};
        use super::super::{
            Module, ModuleKind, compile_workbook_module, compile_workbook_module_with_references,
            project_diagnostics_with_references,
        };
        use crate::vba_host::{WorkbookEventRuntime, WorkbookExecution};
        use ibis_doc_model::Document;

        let editor = super::EditorCompletions::default();
        for (library, priority, value) in [("Second", 5, 7), ("First", 1, -3)] {
            editor.add_reference_type(CatalogType {
                library: library.into(),
                name: "CompareMode".into(),
                priority,
                library_id: CatalogLibraryId {
                    guid: priority as u128,
                    major: 1,
                    minor: 0,
                    lcid: 0,
                },
                enumeration: true,
                object_type: false,
                members: vec![CatalogMember {
                    name: "ModeText".into(),
                    detail: format!("Const As Long = {value}"),
                    kind: lsp_types::CompletionItemKind::CONSTANT,
                    result: None,
                    enum_value: Some(value),
                }],
            });
        }
        let references = editor.reference_bindings();
        let constants = &references.longs;
        assert!(std::sync::Arc::ptr_eq(
            constants,
            &editor.reference_bindings().longs
        ));
        assert_eq!(constants.get("modetext"), Some(&-3));
        assert_eq!(constants.get("comparemode.modetext"), Some(&-3));
        assert_eq!(constants.get("second.modetext"), Some(&7));
        assert_eq!(constants.get("second.comparemode.modetext"), Some(&7));
        assert_eq!(constants.get("first.comparemode.modetext"), Some(&-3));

        let module = |name: &str, source: &str| Module {
            name: name.into(),
            kind: ModuleKind::Standard,
            source: source.into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
            code_page: 1252,
            compiler_constants: Default::default(),
        };
        let modules = [
            module(
                "Main",
                r#"
Option Explicit
Public Const DefaultMode As Long = Second.CompareMode.ModeText + 1
Sub Run()
    Debug.Print DefaultMode, ModeText, First.ModeText, CompareMode.ModeText, VarType(Second.ModeText)
    Debug.Print Helpers.Snapshot(), fIRST.cOMPAREmODE.mODEtEXT
End Sub
Sub Shadow()
    Dim ModeText As Long
    ModeText = 12
    Debug.Print ModeText, Second.ModeText
End Sub
Sub ShadowLibrary()
    Dim Second As New CompareNode
    Set Second.CompareMode = New CompareNode
    Second.CompareMode.ModeText = 84
    Debug.Print Second.CompareMode.ModeText
End Sub
Sub InvalidCall()
    On Error Resume Next
    Debug.Print Second.CompareMode.ModeText(1)
    Debug.Print Err.Number
End Sub
"#,
            ),
            module(
                "Helpers",
                "Public Function Snapshot() As Long\nSnapshot = Second.CompareMode.ModeText\nEnd Function",
            ),
            Module {
                kind: ModuleKind::Class,
                ..module("CompareNode", "Public CompareMode As CompareNode\nPublic ModeText As Long")
            },
        ];
        assert!(compile_workbook_module(&modules, 0, &[]).is_err());
        assert!(project_diagnostics_with_references(&modules, &[], references.clone()).is_empty());
        let mut runner =
            compile_workbook_module_with_references(&modules, 0, &[], references.clone()).unwrap();
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let run = runner.invoke(&mut document, sheet, "Run", &[]).unwrap();
        assert_eq!(run.immediate_output, ["8\t-3\t-3\t-3\t3", "7\t-3"]);
        let local = runner.invoke(&mut document, sheet, "Shadow", &[]).unwrap();
        assert_eq!(local.immediate_output, ["12\t7"]);
        let shadow = runner.invoke(&mut document, sheet, "ShadowLibrary", &[]).unwrap();
        assert_eq!(shadow.immediate_output, ["84"]);
        let invalid_call = runner.invoke(&mut document, sheet, "InvalidCall", &[]).unwrap();
        assert_eq!(invalid_call.immediate_output, ["450"]);
        let runtime = WorkbookEventRuntime::default();
        let event_dispatch = runtime
            .clone()
            .dispatch(
                &mut document,
                sheet,
                WorkbookExecution::Procedure {
                    runner: &mut runner,
                    procedure: "Run",
                    form: None,
                    arguments: &mut [],
                },
                &mut Default::default(),
                None,
                &mut true,
            )
            .unwrap();
        assert_eq!(event_dispatch.immediate_output, run.immediate_output);
        assert!(runner.uses_reference_constants(constants));
        assert!(!runner.uses_reference_constants(&Default::default()));
    }

    #[test]
    fn declares_registered_enum_types_without_loading_automation_classes() {
        use super::super::references::{CatalogLibraryId, CatalogType};
        use super::super::{
            Module, ModuleKind, compile_workbook_module_with_references,
            project_diagnostics_with_references,
        };
        use ibis_doc_model::Document;

        let editor = super::EditorCompletions::default();
        for (library, name, priority, enumeration) in [
            ("Vendor", "AccessMode", 2, true),
            ("Vendor", "Collision", 2, true),
            ("Legacy", "ShadowedMode", 1, false),
            ("Other", "ShadowedMode", 3, true),
            ("Excel", "Range", 4, true),
        ] {
            editor.add_reference_type(CatalogType {
                library: library.into(),
                name: name.into(),
                library_id: CatalogLibraryId {
                    guid: priority as u128,
                    major: 1,
                    minor: 0,
                    lcid: 0,
                },
                priority,
                enumeration,
                object_type: !enumeration,
                members: vec![],
            });
        }
        let references = editor.reference_bindings();
        assert!(references.longs.is_empty());
        assert!(!references.enums.contains("shadowedmode"));
        assert!(references.enums.contains("other.shadowedmode"));
        let module = |name: &str, kind, source: &str| Module {
            name: name.into(),
            kind,
            source: source.into(),
            draft: None,
            read_only: false,
            design: None,
            form_objects: None,
            code_page: 1252,
            compiler_constants: Default::default(),
        };
        let metadata_only = [module(
            "Runner",
            ModuleKind::Standard,
            r#"
Sub Check()
    Dim first As ShadowedMode, qualified As Legacy.ShadowedMode
    Set first = Nothing
    Set qualified = first
    Debug.Print first Is Nothing, qualified Is Nothing
    On Error Resume Next
    Set first = New Legacy.ShadowedMode
    Debug.Print Err.Number
End Sub
"#,
        )];
        assert!(project_diagnostics_with_references(&metadata_only, &[], references.clone()).is_empty());
        let mut bound = compile_workbook_module_with_references(
            &metadata_only, 0, &[], references.clone(),
        ).unwrap();
        let mut book = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = book.presentation().slides[0].id;
        let output = bound.invoke(&mut book, sheet, "Check", &[]).unwrap();
        assert_eq!(output.immediate_output, ["True\tTrue", "429"]);
        let approved = [ibis_vba::AutomationClass {
            name: "ShadowedMode".into(), object_type: "Trusted".into(), program_id: "Trusted.Mode".into(),
        }];
        let merged = references.with_interfaces(&approved);
        assert_eq!(merged.len(), 2);
        assert_eq!(merged[0].program_id, "Trusted.Mode");
        assert!(merged[1].program_id.is_empty());
        let modules = [
            module(
                "Runner",
                ModuleKind::Standard,
                r#"
Option Explicit
Sub Check()
    Dim native As AccessMode, otherValue As Other.ShadowedMode
    Dim classValue As New Collision
    Dim qualified As Vendor.Collision
    Dim builtIn As Excel.Range
    Set builtIn = Range("A1")
    native = -10
    otherValue = 33
    qualified = Translate(native)
    classValue.Marker = 9
    Debug.Print VarType(native), VarType(otherValue), qualified, classValue.Marker, builtIn.Address
End Sub
"#,
            ),
            module(
                "Library",
                ModuleKind::Standard,
                r#"
Public Function Translate(ByVal value As Vendor.AccessMode) As AccessMode
    Translate = value + 3
End Function
"#,
            ),
            module("Collision", ModuleKind::Class, "Public Marker As Long"),
        ];
        assert!(project_diagnostics_with_references(&modules, &[], references.clone()).is_empty());
        let mut runner =
            compile_workbook_module_with_references(&modules, 0, &[], references.clone()).unwrap();
        let mut document = Document::new(ibis_formats::blank(ibis_formats::Kind::Workbook));
        let sheet = document.presentation().slides[0].id;
        let result = runner.invoke(&mut document, sheet, "Check", &[]).unwrap();
        assert_eq!(result.immediate_output, ["3\t3\t-7\t9\t$A$1"]);
        let unknown = [module(
            "Runner",
            ModuleKind::Standard,
            "Sub Check()\nDim state As Missing.AccessMode\nEnd Sub",
        )];
        assert!(!project_diagnostics_with_references(&unknown, &[], references.clone()).is_empty());
        let invalid = [module(
            "Runner",
            ModuleKind::Standard,
            "Sub Check()\nDim state As New Vendor.AccessMode\nEnd Sub",
        )];
        assert!(!project_diagnostics_with_references(&invalid, &[], references).is_empty());
    }

    #[test]
    fn chains_reference_members_only_through_exact_browsed_return_types() {
        use super::super::references::{
            CatalogLibraryId, CatalogMember, CatalogReturn, CatalogType,
        };
        use super::{EditorCompletions, items_at};

        let target = CatalogLibraryId {
            guid: 1,
            major: 2,
            minor: 1,
            lcid: 0,
        };
        let provider = EditorCompletions::default();
        let catalog = |library: &str, name: &str, id, priority, member, result| CatalogType {
            library: library.into(),
            library_id: id,
            name: name.into(),
            priority,
            enumeration: false,
            object_type: true,
            members: vec![CatalogMember {
                name: member,
                detail: "Property Get".into(),
                kind: lsp_types::CompletionItemKind::PROPERTY,
                result,
                enum_value: None,
            }],
        };
        provider.add_reference_type(catalog(
            "FactoryLib",
            "Factory",
            CatalogLibraryId { guid: 2, ..target },
            1,
            "Open".into(),
            Some(CatalogReturn {
                library_id: target,
                name: "Entry".into(),
            }),
        ));
        provider.add_reference_type(catalog(
            "Wrong",
            "Entry",
            CatalogLibraryId { guid: 3, ..target },
            0,
            "Unrelated".into(),
            None,
        ));
        provider.add_reference_type(catalog(
            "Old",
            "Entry",
            CatalogLibraryId { minor: 0, ..target },
            2,
            "OldVersion".into(),
            None,
        ));
        let complete = |source: &str| {
            items_at(
                &ropey::Rope::from_str(source),
                source.len(),
                &provider.context.borrow(),
            )
            .map_or_else(Vec::new, |(_, items)| {
                items.into_iter().map(|item| item.label).collect::<Vec<_>>()
            })
        };
        let chain = "Sub Test()\nDim source As FactoryLib.Factory\nDebug.Print source.Open(1).";
        assert!(complete(chain).is_empty());
        provider.add_reference_type(catalog(
            "Aliased",
            "Entry",
            target,
            3,
            "Owner".into(),
            Some(CatalogReturn {
                library_id: target,
                name: "Entry".into(),
            }),
        ));
        assert_eq!(complete(chain), ["Owner"]);
        assert_eq!(complete(&format!("{chain}Owner.")), ["Owner"]);
        let definition = |source: &str| {
            let offset = source.rfind("Owner").unwrap();
            super::reference_definition(source, offset, &provider.context.borrow())
        };
        assert_eq!(
            definition(&format!("{chain}Owner")),
            Some("Aliased.Entry.Owner\nProperty Get".to_owned())
        );
        let type_source = "Sub Test()\nDim item As Aliased.Entry";
        assert_eq!(
            super::reference_definition(
                type_source,
                type_source.rfind("Entry").unwrap(),
                &provider.context.borrow(),
            ),
            Some("Aliased.Entry\nProperty Get".into())
        );
        let shadowed = "Sub Test()\nDim source As Long\nDebug.Print source.Open(1).Owner";
        assert_eq!(definition(shadowed), None);
    }

    fn definition_test_module(
        name: &str,
        kind: super::ModuleKind,
        source: &str,
        draft: Option<&str>,
    ) -> super::Module {
        super::Module {
            name: name.into(),
            kind,
            source: source.into(),
            draft: draft.map(str::to_owned),
            code_page: 1252,
            compiler_constants: Default::default(),
            design: None,
            form_objects: None,
            read_only: false,
        }
    }

    #[test]
    fn resolves_public_project_definitions_from_qualified_and_unqualified_calls() {
        use super::{EditorCompletions, ModuleKind, definition_link};
        let make_module = definition_test_module;
        let modules = [
            make_module("Current", ModuleKind::Standard, "", None),
            make_module(
                "Helpers",
                ModuleKind::Standard,
                "Public Sub Old()\nEnd Sub",
                Some(
                    "Private Sub Hidden()\nEnd Sub\nPublic Sub Build()\nEnd Sub\nPublic Const Limit = 2\nPublic Type RecordItem\nCode As Long\nEnd Type",
                ),
            ),
            make_module(
                "Shared",
                ModuleKind::Standard,
                "Public Sub Build()\nEnd Sub",
                None,
            ),
            make_module(
                "Sheet1",
                ModuleKind::Document,
                "Public Sub DocumentOnly()\nEnd Sub",
                None,
            ),
            make_module("Report", ModuleKind::Class, "Attribute VB_Name = \"Report\"\nOption Explicit", None),
            make_module("EntryForm", ModuleKind::Form, "Option Explicit", None),
        ];
        let provider = EditorCompletions::default();
        provider.set_project(&modules, 0, None);
        let context = provider.context.borrow();
        let link_at = |body: &str, token: &str| {
            let source = format!("Sub Main()\n{body}\nEnd Sub");
            let offset = source.rfind(token).unwrap() + 1;
            definition_link(&ropey::Rope::from_str(&source), offset, &context)
        };
        let class = link_at("Dim item As New Report", "Report").unwrap();
        assert_eq!(class.target_uri.as_str(), "vba://project-module/4");
        assert_eq!(class.target_range.start.line, 1);
        let form = link_at("Dim dialog As EntryForm", "EntryForm").unwrap();
        assert_eq!(form.target_uri.as_str(), "vba://project-module/5");
        for call in [
            r#"Application.OnTime TimeSerial(9, 30, 0), "Helpers.Build""#,
            r#"Call Application.OnTime(Procedure:="Helpers.Build", EarliestTime:=Now)"#,
            r#"OnKey "^k", "Helpers.Build""#,
            r#"Application.OnRepeat "Repeat", "Helpers.Build""#,
            r#"Application.OnUndo "Undo", "Helpers.Build""#,
        ] {
            assert_eq!(link_at(call, "Build").unwrap().target_uri.as_str(), "vba://project-module/1");
        }
        for call in [
            r#"Application.OnUndo "Helpers.Build", "Main""#,
            r#"Application.OnTime Now, "Main", LatestTime:="Helpers.Build""#,
            r#"other.OnTime Now, "Helpers.Build""#,
            r#"Application.OnKey "^j", "Helpers.Build" & suffix"#,
            "Dim OnTime As Variant\nOnTime Now, \"Helpers.Build\"",
        ] {
            assert!(link_at(call, "Build").is_none(), "{call}");
        }
        let typed = "Dim prefix As String\nprefix = \"Helpers.\"";
        let callback = "Application.OnTime Now, prefix & \"Build\"";
        let link = link_at(&format!("{typed}\n{callback}\nprefix = \"Other.\""), "Build").unwrap();
        assert_eq!(link.target_uri.as_str(), "vba://project-module/1");
        assert!(link_at(&format!("{typed}\nReassign prefix\n{callback}"), "Build").is_none());
        assert!(link_at(&format!("{typed}\nIf flag Then prefix = \"Other.\"\n{callback}"), "Build").is_none());
        let folded = link_at("Const owner = \"Help\" & \"ers.\"\nCall Application.Run(owner & (\"Bu\" & \"ild\"), 1)", "ild").unwrap();
        assert_eq!(folded.target_uri.as_str(), "vba://project-module/1");
        assert!(link_at("Application.Run \"Helpers.Build\", \"Helpers.Build\"", "Build").is_none());
        let dynamic = link_at(r#"Call Application.Run("Helpers.Build", 1)"#, "Build").unwrap();
        assert_eq!(dynamic.target_uri.as_str(), "vba://project-module/1");
        assert_eq!(dynamic.target_range.start.line, 2);
        assert_eq!(link_at(r#"Run "Main""#, "Main").unwrap().target_uri.as_str(), "vba://current-module");
        for arg in [r#"Application.Run "Build""#, r#"Application.Run "Helpers.Hidden""#,
            r#"Application.Run "Helpers.Limit""#, r#"Application.Run "Helpers.Build" & suffix"#,
            r#"Debug.Print "Helpers.Build""#, r#"other.Run "Helpers.Build""#,
            r#"Application.Run "External.xlsm!Helpers.Build""#] {
            let token = if arg.contains("Hidden") { "Hidden" } else if arg.contains("Limit") { "Limit" } else { "Build" };
            assert!(link_at(arg, token).is_none(), "{arg}");
        }
        let standard = link_at("Call Helpers.Build()", "Helpers").unwrap();
        assert_eq!(standard.target_uri.as_str(), "vba://project-module/1");
        let local = link_at("Dim Helpers As Object
Call Helpers.Build()", "Helpers").unwrap();
        assert_eq!(local.target_uri.as_str(), "vba://current-module");
        let record = link_at(
            "Dim Helpers As Object\nDim entry As Helpers.RecordItem",
            "RecordItem",
        ).unwrap();
        assert_eq!(record.target_uri.as_str(), "vba://project-module/1");
        assert_eq!(record.target_range.start.line, 5);
        let build = link_at("Call Helpers.Build()", "Build").unwrap();
        assert_eq!(build.target_uri.as_str(), "vba://project-module/1");
        assert_eq!(build.target_range.start.line, 2);
        let continued = link_at("Call Helpers. _\r\n    Build()", "Build").unwrap();
        assert_eq!(continued.target_uri, build.target_uri);
        assert_eq!(continued.target_range, build.target_range);
        assert!(link_at("Call Helpers. _\n  ' Build()", "Build").is_none());

        let limit = link_at("Debug.Print Limit", "Limit").unwrap();
        assert_eq!(limit.target_range.start.line, 4);
        assert!(link_at("Call Build()", "Build").is_none());
        assert!(link_at("Call Helpers.Hidden()", "Hidden").is_none());
        let document = link_at("Call Sheet1.DocumentOnly()", "DocumentOnly").unwrap();
        assert_eq!(document.target_uri.as_str(), "vba://project-module/3");
        assert!(link_at("Dim Helpers As Object\nCall Helpers.Build()", "Build").is_none());
        assert!(link_at("Call Obj.Helpers.Build()", "Build").is_none());
        assert!(link_at("Call Helpers.Old()", "Old").is_none());
    }

    #[test]
    fn definition_navigates_let_and_set_accessors_for_assignments() {
        use super::{EditorCompletions, ModuleKind, definition_link};
        let class = "Public Property Get Item(ByVal index As Long) As Variant\nEnd Property\nPublic Property Let Item(ByVal index As Long, ByVal value As Variant)\nEnd Property\nPublic Property Set Item(ByVal index As Long, ByVal value As Object)\nEnd Property\nPublic Property Get ReadOnlyItem() As Long\nEnd Property\nPrivate Property Let ReadOnlyItem(ByVal value As Long)\nEnd Property";
        let modules = [
            definition_test_module("Main", ModuleKind::Standard, "", None),
            definition_test_module("EntryBox", ModuleKind::Class, class, None),
        ];
        let provider = EditorCompletions::default();
        provider.set_project(&modules, 0, None);
        let context = provider.context.borrow();
        let link = |body: &str, member: &str| {
            let source = format!("Sub Main()\nDim box As New EntryBox\n{body}\nEnd Sub");
            definition_link(&ropey::Rope::from_str(&source), source.rfind(member).unwrap() + 1, &context)
        };
        for (body, line) in [
            ("Debug.Print box.Item(1)", 0),
            ("If box.Item(1) = 3 Then Debug.Print 0", 0),
            ("x = box.Item(1) = 3", 0),
            ("box.Item(1) = 7", 2),
            ("If ready Then Let box.Item(1) = 7", 2),
            ("Debug.Print 0: Let box.Item(1) = 7", 2),
            ("Set box.Item(1) = obj", 4),
            ("With box\nSet .Item(2) = obj\nEnd With", 4),
        ] {
            let target = link(body, "Item").unwrap_or_else(|| panic!("{body}"));
            assert_eq!(target.target_uri.as_str(), "vba://project-module/1");
            assert_eq!(target.target_range.start.line, line, "{body}");
        }
        assert!(link("box.ReadOnlyItem = 7", "ReadOnlyItem").is_none());
        assert_eq!(link("x = box.ReadOnlyItem", "ReadOnlyItem").unwrap().target_range.start.line, 6);
    }

    #[test]
    fn worksheet_and_workbook_code_names_expose_public_code_and_excel_members() {
        use super::{EditorCompletions, ModuleKind, definition_link};
        let modules = [
            definition_test_module("Main", ModuleKind::Standard, "", None),
            definition_test_module(
                "DataCode",
                ModuleKind::Document,
                "Public Function Snapshot() As Range\nEnd Function\nPrivate Sub Hidden()\nEnd Sub",
                None,
            ),
            definition_test_module("BookCode", ModuleKind::Document, "Option Explicit", None),
        ];
        let provider = EditorCompletions::default();
        provider.set_project(&modules, 0, Some(2));
        let context = provider.context.borrow();
        for (source, expected) in [
            ("DataCode.Snap", "Snapshot"),
            ("DataCode.Snapshot().Addr", "Address"),
            ("DataCode.Range(\"A1\").Addr", "Address"),
            ("BookCode.Worksheets(1).Ran", "Range"),
            ("BookCode.FileF", "FileFormat"),
        ] {
            let (_, items) = candidates(source, source.len(), &context).unwrap();
            assert!(items.iter().any(|(name, _, _)| name == expected), "{source}: {items:?}");
        }
        let code = "DataCode.Snapshot()";
        let link = definition_link(&ropey::Rope::from_str(code), 10, &context).unwrap();
        assert_eq!(link.target_uri.as_str(), "vba://project-module/1");
        assert_eq!(link.target_range.start.line, 0);
        for (code, member) in [
            ("DataCode.Hidden", "Hidden"),
            ("DataCode.Range(\"A1\")", "Range"),
            ("Dim DataCode As Object\nDataCode.Snapshot()", "Snapshot"),
        ] {
            assert!(definition_link(
                &ropey::Rope::from_str(code), code.rfind(member).unwrap() + 1, &context,
            ).is_none(), "{code}");
        }
    }

    #[test]
    fn source_enumerations_complete_and_navigate_with_project_visibility() {
        use super::{CompletionItemKind, EditorCompletions, ModuleKind, definition_link};
        let definitions = "Enum JobState\r\n    JobPending = 1\r\n    JobDone\r\nEnd Enum\r\nPrivate Enum JobHidden\r\n    JobSecret\r\nEnd Enum";
        let duplicate = "Public Enum AnotherState\n    JobPending\nEnd Enum";
        let modules = [
            definition_test_module("Main", ModuleKind::Standard, "", None),
            definition_test_module("Types", ModuleKind::Standard, definitions, None),
            definition_test_module("Duplicate", ModuleKind::Standard, duplicate, None),
        ];
        let provider = EditorCompletions::default();
        provider.set_project(&modules, 0, None);
        let context = provider.context.borrow();
        let link_at = |body: &str, token: &str| {
            let source = format!("Sub Run()\n{body}\nEnd Sub");
            definition_link(
                &ropey::Rope::from_str(&source),
                source.rfind(token).unwrap() + 1,
                &context,
            )
        };
        for (expression, token, line) in [
            ("Dim state As JobState", "JobState", 0),
            ("Debug.Print JobState.JobPending", "JobState", 0),
            ("Debug.Print JobState. _\r\n JobPending", "JobPending", 1),
            ("Debug.Print JobDone", "JobDone", 2),
        ] {
            let link = link_at(expression, token).unwrap();
            assert_eq!(link.target_uri.as_str(), "vba://project-module/1");
            assert_eq!(link.target_range.start.line, line);
        }
        for (expression, token) in [
            ("Debug.Print JobPending", "JobPending"),
            ("Debug.Print JobState.JobSecret", "JobSecret"),
            ("Debug.Print JobHidden.JobSecret", "JobSecret"),
            ("Dim state As Types.JobState", "JobState"),
            ("Dim state As New JobState", "JobState"),
            ("Dim JobState As Object\nDebug.Print JobState.JobDone", "JobDone"),
        ] {
            assert!(link_at(expression, token).is_none(), "{expression}");
        }
        let local = link_at("Const JobDone = 8\nDebug.Print JobDone", "JobDone").unwrap();
        assert_eq!(local.target_uri.as_str(), "vba://current-module");
        assert_eq!(local.target_range.start.line, 1);

        for (expression, expected) in [
            ("Dim state As Job", vec!["JobState"]),
            ("Dim state As New Job", vec![]),
            ("Debug.Print JobState.", vec!["JobDone", "JobPending"]),
            ("Debug.Print Job", vec!["JobDone"]),
        ] {
            let source = format!("Sub Run()\n{expression}\nEnd Sub");
            let caret = source.find(expression).unwrap() + expression.len();
            let (_, items) = super::candidates(&source, caret, &context).unwrap();
            let enums = items.iter().filter_map(|(name, _, kind)| {
                matches!(*kind, CompletionItemKind::ENUM | CompletionItemKind::ENUM_MEMBER)
                    .then_some(name.as_str())
            }).collect::<Vec<_>>();
            assert_eq!(enums, expected, "{expression}");
        }

        let source = format!("{definitions}\nSub Run()\nDebug.Print JobSecret\nEnd Sub");
        let link = definition_link(
            &ropey::Rope::from_str(&source),
            source.rfind("JobSecret").unwrap() + 1,
            &ModuleContext::default(),
        ).unwrap();
        assert_eq!(link.target_uri.as_str(), "vba://current-module");
        assert_eq!(link.target_range.start.line, 5);
    }

    #[test]
    fn bare_variant_declarations_and_parameters_shadow_project_bindings() {
        use super::{EditorCompletions, ModuleKind, definition_link};
        let project = [
            definition_test_module("Current", ModuleKind::Standard, "", None),
            definition_test_module(
                "Shared",
                ModuleKind::Standard,
                "Public first As Long, counters As Range, loose\nPrivate Const one = 1, two = 2",
                None,
            ),
        ];
        let provider = EditorCompletions::default();
        provider.set_project(&project, 0, None);
        let context = provider.context.borrow();
        let source = "Sub Check(ByVal input, row As Range, Optional loose)\nDim first, Range, cells(2, 3) As Range, tail\nDebug.Print input, loose, tail, cells(1, 1).Addr, counters.Addr, Range.Addr, row.Addr, two\nEnd Sub";
        let rope = ropey::Rope::from_str(source);
        for (name, line) in [("input", 0), ("loose", 0), ("tail", 1), ("Range", 1)] {
            let link = definition_link(&rope, source.rfind(name).unwrap() + 1, &context).unwrap();
            assert_eq!(link.target_uri.as_str(), "vba://current-module");
            assert_eq!(link.target_range.start.line, line);
        }
        for receiver in ["cells(1, 1)", "counters", "row"] {
            let expression = format!("{receiver}.Addr");
            let caret = source.rfind(&expression).unwrap() + expression.len();
            let (_, items) = candidates(source, caret, &context).unwrap();
            assert!(items.iter().any(|(name, _, _)| name == "Address"), "{receiver}");
        }
        let caret = source.rfind("Range.Addr").unwrap() + "Range.Addr".len();
        assert!(candidates(source, caret, &context).is_none());
        assert!(definition_link(&rope, source.rfind("two").unwrap() + 1, &context).is_none());

        let source = "Sub Check()\nDebug.Print loose\nEnd Sub";
        let link = definition_link(
            &ropey::Rope::from_str(source), source.find("loose").unwrap(), &context,
        ).unwrap();
        assert_eq!(link.target_uri.as_str(), "vba://project-module/1");
    }

    #[test]
    fn definition_navigates_procedure_local_named_and_numbered_branch_labels() {
        let text = "Sub First()\r\nGoTo Finish\r\nOn route GoSub Ready, _\r\n    0010\r\nOn Error GoTo rEaDy\r\nResume 10\r\nReady: Return\r\n10 Exit Sub\r\nFinish:\r\nEnd Sub\r\nSub Second()\r\nFinish:\r\nGoTo Ready\r\nEnd Sub\r\n";
        let rope = ropey::Rope::from_str(text);
        for (reference, name, destination) in [
            ("GoTo Finish", "Finish", "Finish:"),
            ("GoSub Ready", "Ready", "Ready:"),
            ("    0010", "0010", "10 Exit"),
            ("GoTo rEaDy", "rEaDy", "Ready:"),
            ("Resume 10", "10", "10 Exit"),
        ] {
            let caret = text.find(reference).unwrap() + reference.find(name).unwrap() + 1;
            let link = super::definition_link(&rope, caret, &ModuleContext::default()).unwrap();
            assert_eq!(link.target_uri.as_str(), "vba://current-module");
            assert_eq!(
                rope.position_to_offset(&link.target_selection_range.start),
                text.find(destination).unwrap(),
            );
        }
        let missing = text.rfind("GoTo Ready").unwrap() + "GoTo ".len();
        assert!(super::definition_link(&rope, missing, &ModuleContext::default()).is_none());
    }

    #[test]
    fn completion_offers_only_labels_in_the_active_procedure() {
        let text = "Sub First()\nDim RetryLimit As Long\nOn Error GoTo Re\nOn route GoSub Finish, \nResume \nRetry: Return\n100 Return\nFinish: Exit Sub\nEnd Sub\nSub Second()\nRest: Exit Sub\nEnd Sub\n";
        for (location, expected) in [
            ("GoTo Re", vec!["Retry"]),
            ("GoSub Finish, ", vec!["100", "Finish", "Retry"]),
            ("Resume ", vec!["100", "Finish", "Next", "Retry"]),
        ] {
            let offset = text.find(location).unwrap() + location.len();
            let (_, items) = super::candidates(text, offset, &ModuleContext::default()).unwrap();
            assert_eq!(items.into_iter().map(|(name, _, _)| name).collect::<Vec<_>>(), expected);
        }
    }

    #[test]
    fn definition_picks_shadowing_locals_and_ignores_member_names() {
        let source = "Private total As Long
Sub Main()
Dim total As Long
Debug.Print total
End Sub
";
        let use_at = source.rfind("total").unwrap();
        let rope = ropey::Rope::from_str(source);
        let link = super::definition_link(&rope, use_at + 1, &ModuleContext::default()).unwrap();
        let target = rope.position_to_offset(&link.target_range.start)
            ..rope.position_to_offset(&link.target_range.end);
        assert_eq!(target.start, source.find("Dim total").unwrap() + 4);
        let source = "Private Name As String
Sub Main()
Debug.Print ActiveSheet.Name
End Sub
";
        let rope = ropey::Rope::from_str(source);
        assert!(
            super::definition_link(
                &rope,
                source.rfind("Name").unwrap(),
                &ModuleContext::default()
            )
            .is_none()
        );
    }

    #[test]
    fn definition_follows_the_implicit_receiver_in_a_class_with_block() {
        let source = "Private stored As Range\nSub Main()\nWith Me\n    Set .stored = Range(\"A1\")\nEnd With\nEnd Sub\n";
        let context = ModuleContext {
            current_class: Some("TestClass".into()),
            ..Default::default()
        };
        let rope = ropey::Rope::from_str(source);
        let link =
            super::definition_link(&rope, source.rfind("stored").unwrap(), &context).unwrap();
        assert_eq!(link.target_uri.as_str(), "vba://current-module");
        assert_eq!(link.target_range.start.line, 0);
        assert_eq!(link.target_range.start.character, 8);
    }
}
