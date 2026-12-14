// SPDX-License-Identifier: AGPL-3.0-only

use super::{Enumerations, LibraryId};

pub(super) fn library_guid(id: &LibraryId<'_>) -> Option<u128> {
    match (id.major, id.minor) {
        (2, 8)
            if id
                .guid
                .eq_ignore_ascii_case("{2A75196C-D9EB-4129-B803-931327F72D5C}") =>
        {
            Some(0x2a75196c_d9eb_4129_b803_931327f72d5c)
        }
        (6, 1)
            if id
                .guid
                .eq_ignore_ascii_case("{B691E011-1797-432E-907A-4D8C69339129}") =>
        {
            Some(0xb691e011_1797_432e_907a_4d8c69339129)
        }
        _ => None,
    }
}

// The ADO types used when declaring a command, binding its parameters, or
// reading a disconnected recordset. Source: Microsoft ADO enumerations.
pub(super) const ENUMS: Enumerations = &[
    ("StreamTypeEnum", &[("adTypeBinary", 1), ("adTypeText", 2)]),
    ("StreamReadEnum", &[("adReadAll", -1), ("adReadLine", -2)]),
    ("StreamWriteEnum", &[("adWriteChar", 0), ("adWriteLine", 1)]),
    (
        "LineSeparatorsEnum",
        &[("adCRLF", -1), ("adCR", 13), ("adLF", 10)],
    ),
    (
        "SaveOptionsEnum",
        &[("adSaveCreateNotExist", 1), ("adSaveCreateOverWrite", 2)],
    ),
    (
        "StreamOpenOptionsEnum",
        &[
            ("adOpenStreamAsync", 1),
            ("adOpenStreamFromRecord", 4),
            ("adOpenStreamUnspecified", -1),
        ],
    ),
    (
        "DataTypeEnum",
        &[
            ("adArray", 0x2000),
            ("adBigInt", 20),
            ("adBinary", 128),
            ("adBoolean", 11),
            ("adBSTR", 8),
            ("adChapter", 136),
            ("adChar", 129),
            ("adCurrency", 6),
            ("adDate", 7),
            ("adDBDate", 133),
            ("adDBTime", 134),
            ("adDBTimeStamp", 135),
            ("adDecimal", 14),
            ("adDouble", 5),
            ("adEmpty", 0),
            ("adError", 10),
            ("adFileTime", 64),
            ("adGUID", 72),
            ("adIDispatch", 9),
            ("adInteger", 3),
            ("adIUnknown", 13),
            ("adLongVarBinary", 205),
            ("adLongVarChar", 201),
            ("adLongVarWChar", 203),
            ("adNumeric", 131),
            ("adPropVariant", 138),
            ("adSingle", 4),
            ("adSmallInt", 2),
            ("adTinyInt", 16),
            ("adUnsignedBigInt", 21),
            ("adUnsignedInt", 19),
            ("adUnsignedSmallInt", 18),
            ("adUnsignedTinyInt", 17),
            ("adUserDefined", 132),
            ("adVarBinary", 204),
            ("adVarChar", 200),
            ("adVariant", 12),
            ("adVarNumeric", 139),
            ("adVarWChar", 202),
            ("adWChar", 130),
        ],
    ),
    (
        "CursorLocationEnum",
        &[
            ("adUseNone", 1),
            ("adUseServer", 2),
            ("adUseClient", 3),
            ("adUseClientBatch", 3),
        ],
    ),
    (
        "CursorTypeEnum",
        &[
            ("adOpenUnspecified", -1),
            ("adOpenForwardOnly", 0),
            ("adOpenKeyset", 1),
            ("adOpenDynamic", 2),
            ("adOpenStatic", 3),
        ],
    ),
    (
        "LockTypeEnum",
        &[
            ("adLockUnspecified", -1),
            ("adLockReadOnly", 1),
            ("adLockPessimistic", 2),
            ("adLockOptimistic", 3),
            ("adLockBatchOptimistic", 4),
        ],
    ),
    (
        "CommandTypeEnum",
        &[
            ("adCmdUnspecified", -1),
            ("adCmdText", 1),
            ("adCmdTable", 2),
            ("adCmdStoredProc", 4),
            ("adCmdUnknown", 8),
            ("adCmdFile", 256),
            ("adCmdTableDirect", 512),
        ],
    ),
    (
        "ParameterDirectionEnum",
        &[
            ("adParamUnknown", 0),
            ("adParamInput", 1),
            ("adParamOutput", 2),
            ("adParamInputOutput", 3),
            ("adParamReturnValue", 4),
        ],
    ),
    (
        "ObjectStateEnum",
        &[
            ("adStateClosed", 0),
            ("adStateOpen", 1),
            ("adStateConnecting", 2),
            ("adStateExecuting", 4),
            ("adStateFetching", 8),
        ],
    ),
    (
        "EditModeEnum",
        &[
            ("adEditNone", 0),
            ("adEditInProgress", 1),
            ("adEditAdd", 2),
            ("adEditDelete", 4),
        ],
    ),
    (
        "FieldAttributeEnum",
        &[
            ("adFldUnspecified", -1),
            ("adFldMayDefer", 0x0002),
            ("adFldUpdatable", 0x0004),
            ("adFldUnknownUpdatable", 0x0008),
            ("adFldFixed", 0x0010),
            ("adFldIsNullable", 0x0020),
            ("adFldMayBeNull", 0x0040),
            ("adFldLong", 0x0080),
            ("adFldRowID", 0x0100),
            ("adFldRowVersion", 0x0200),
            ("adFldCacheDeferred", 0x1000),
            ("adFldIsChapter", 0x2000),
            ("adFldNegativeScale", 0x4000),
            ("adFldIsRowURL", 0x1_0000),
            ("adFldIsDefaultStream", 0x2_0000),
            ("adFldIsCollection", 0x4_0000),
        ],
    ),
    (
        "ParameterAttributesEnum",
        &[
            ("adParamSigned", 16),
            ("adParamNullable", 64),
            ("adParamLong", 128),
        ],
    ),
    (
        "RecordStatusEnum",
        &[
            ("adRecOK", 0),
            ("adRecNew", 0x0001),
            ("adRecModified", 0x0002),
            ("adRecDeleted", 0x0004),
            ("adRecUnmodified", 0x0008),
            ("adRecInvalid", 0x0010),
            ("adRecMultipleChanges", 0x0040),
            ("adRecPendingChanges", 0x0080),
            ("adRecCanceled", 0x0100),
            ("adRecCantRelease", 0x0400),
            ("adRecConcurrencyViolation", 0x0800),
            ("adRecIntegrityViolation", 0x1000),
            ("adRecMaxChangesExceeded", 0x2000),
            ("adRecObjectOpen", 0x4000),
            ("adRecOutOfMemory", 0x8000),
            ("adRecPermissionDenied", 0x1_0000),
            ("adRecSchemaViolation", 0x2_0000),
            ("adRecDBDeleted", 0x4_0000),
        ],
    ),
    (
        "ConnectModeEnum",
        &[
            ("adModeUnknown", 0),
            ("adModeRead", 1),
            ("adModeWrite", 2),
            ("adModeReadWrite", 3),
            ("adModeShareDenyRead", 4),
            ("adModeShareDenyWrite", 8),
            ("adModeShareExclusive", 12),
            ("adModeShareDenyNone", 16),
            ("adModeRecursive", 0x40_0000),
        ],
    ),
    (
        "IsolationLevelEnum",
        &[
            ("adXactUnspecified", -1),
            ("adXactChaos", 16),
            ("adXactReadUncommitted", 256),
            ("adXactBrowse", 256),
            ("adXactReadCommitted", 4096),
            ("adXactCursorStability", 4096),
            ("adXactRepeatableRead", 65536),
            ("adXactSerializable", 0x10_0000),
            ("adXactIsolated", 0x10_0000),
        ],
    ),
    (
        "ExecuteOptionEnum",
        &[
            ("adOptionUnspecified", -1),
            ("adAsyncExecute", 16),
            ("adAsyncFetch", 32),
            ("adAsyncFetchNonBlocking", 64),
            ("adExecuteNoRecords", 128),
            ("adExecuteStream", 1024),
            ("adExecuteRecord", 2048),
        ],
    ),
    (
        "MarshalOptionsEnum",
        &[("adMarshalAll", 0), ("adMarshalModifiedOnly", 1)],
    ),
    (
        "PositionEnum",
        &[("adPosUnknown", -1), ("adPosBOF", -2), ("adPosEOF", -3)],
    ),
    (
        "BookmarkEnum",
        &[
            ("adBookmarkCurrent", 0),
            ("adBookmarkFirst", 1),
            ("adBookmarkLast", 2),
        ],
    ),
    (
        "AffectEnum",
        &[
            ("adAffectCurrent", 1),
            ("adAffectGroup", 2),
            ("adAffectAll", 3),
            ("adAffectAllChapters", 4),
        ],
    ),
    (
        "SearchDirectionEnum",
        &[("adSearchBackward", -1), ("adSearchForward", 1)],
    ),
    (
        "FilterGroupEnum",
        &[
            ("adFilterNone", 0),
            ("adFilterPendingRecords", 1),
            ("adFilterAffectedRecords", 2),
            ("adFilterFetchedRecords", 3),
            ("adFilterPredicate", 4),
            ("adFilterConflictingRecords", 5),
        ],
    ),
];
