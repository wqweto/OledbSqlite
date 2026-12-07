Attribute VB_Name = "mdOsqProps"
'=========================================================================
'
' OledbSqlite
' OLE DB property sets and the property catalog of every provider object
'
' InitDataSourceProps, InitSessionProps and InitRowsetProps fill a
' cOsqProperties with the sets each object supports (DBINIT, DATASOURCE,
' DATASOURCEINFO, SESSION, ROWSET), the property types, defaults and
' read/write flags. Rowset properties are fixed per mode of the rowset
' later (cOsqProperties.frFix). The provider-specific OSQDATASOURCEINFO
' set (Database Handle) and OSQROWSET (Drop Table On Release) belong to the
' DATASOURCEINFOALL and ROWSETALL groups, so ADO lists them in cn.Properties
' and rs.Properties.
'
' Descriptions follow the names other providers use, because ADO exposes
' them as the keys of the Properties collections (e.g. "DBMS Name").
'
'=========================================================================
Option Explicit
DefObj A-Z
'Private Const STR_MODULE_NAME As String = "mdOsqProps"

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsOsqPropSet
    ucsPsDbInit = 0
    ucsPsDataSource = 1
    ucsPsDataSourceInfo = 2
    ucsPsSession = 3
    ucsPsRowset = 4
    ucsPsOsqDataSourceInfo = 5
    ucsPsOsqRowset = 6
    [_ucsPsMax] = 6
End Enum

Public Enum UcsOsqPropSetMask
    ucsPsmDbInit = 1
    ucsPsmDataSource = 2
    ucsPsmDataSourceInfo = 4
    ucsPsmSession = 8
    ucsPsmRowset = 16
    ucsPsmOsqDataSourceInfo = 32
    ucsPsmOsqRowset = 64
End Enum

'=========================================================================
' Constants and member variables
'=========================================================================

Public Const STR_PROVIDER_NAME              As String = "OledbSqlite.dll"
Public Const STR_PROVIDER_FRIENDLY_NAME     As String = "OLE DB Provider for SQLite (OledbSqlite)"
Public Const STR_PROVIDER_VERSION           As String = "01.00.0000"
Public Const STR_PROVIDER_CLSID             As String = "{E3C8A0C0-3BED-499E-9CDF-96D2DBC3F149}"
Public Const STR_DBPROPSET_OSQDATASOURCEINFO As String = "{ADDF6ACA-E945-40E0-93F7-5B122CDC36A4}"
Public Const DBPROP_OSQ_DBHANDLE            As Long = 2
Public Const STR_DBPROPSET_OSQROWSET        As String = "{E0080173-F59E-491D-984B-09E615FADE31}"
Public Const DBPROP_OSQ_DROPTABLE           As Long = 2

Private m_bInit                     As Boolean
Private m_aSetGuid(0 To 6)          As VBGUID
Private m_aSetAllGuid(0 To 6)       As VBGUID
Private m_aSetFlags(0 To 6)         As Long
Private m_uPropertiesInError        As VBGUID

'=========================================================================
' Functions
'=========================================================================

Public Function GetPropSetGuid(ByVal eSet As UcsOsqPropSet) As VBGUID
    pvInit
    GetPropSetGuid = m_aSetGuid(eSet)
End Function

Public Function GetPropSetFlags(ByVal eSet As UcsOsqPropSet) As Long
    pvInit
    GetPropSetFlags = m_aSetFlags(eSet)
End Function

Public Function FindPropSet(uGuid As VBGUID, Optional ByVal AllSets As Boolean) As Long
    Dim lIdx            As Long

    pvInit
    For lIdx = 0 To [_ucsPsMax]
        If AllSets Then
            If IsEqualGuid(uGuid, m_aSetAllGuid(lIdx)) Then
                FindPropSet = lIdx
                Exit Function
            End If
        ElseIf IsEqualGuid(uGuid, m_aSetGuid(lIdx)) Then
            FindPropSet = lIdx
            Exit Function
        End If
    Next
    FindPropSet = -1
End Function

'--- uGuid is the ALL set of the group of eSet e.g. DATASOURCEINFOALL for OSQDATASOURCEINFO
Public Function IsPropSetInGroup(uGuid As VBGUID, ByVal eSet As UcsOsqPropSet) As Boolean
    pvInit
    IsPropSetInGroup = IsEqualGuid(uGuid, m_aSetAllGuid(eSet))
End Function

Public Function IsPropertiesInErrorSet(uGuid As VBGUID) As Boolean
    pvInit
    IsPropertiesInErrorSet = IsEqualGuid(uGuid, m_uPropertiesInError)
End Function

Public Function GetPropSetName(uGuid As VBGUID) As String
    Dim lIdx            As Long

    lIdx = FindPropSet(uGuid)
    If lIdx >= 0 Then
        GetPropSetName = Choose(lIdx + 1, "DBINIT", "DATASOURCE", "DATASOURCEINFO", "SESSION", "ROWSET", "OSQDATASOURCEINFO", "OSQROWSET")
        Exit Function
    End If
    lIdx = FindPropSet(uGuid, AllSets:=True)
    If lIdx >= 0 Then
        GetPropSetName = Choose(lIdx + 1, "DBINITALL", "DATASOURCEALL", "DATASOURCEINFOALL", "SESSIONALL", "ROWSETALL")
        Exit Function
    End If
    If IsPropertiesInErrorSet(uGuid) Then
        GetPropSetName = "PROPERTIESINERROR"
        Exit Function
    End If
    GetPropSetName = GuidToString(uGuid)
End Function

Public Sub InitDataSourceProps(oProps As cOsqProperties)
    Const RW            As Long = DBPROPFLAGS_READ Or DBPROPFLAGS_WRITE
    Const RO            As Long = DBPROPFLAGS_READ

    With oProps
        '--- DBINIT
        .frAdd ucsPsDbInit, DBPROP_AUTH_PASSWORD, vbString, RW, vbNullString, "Password"
        .frAdd ucsPsDbInit, DBPROP_AUTH_PERSIST_SENSITIVE_AUTHINFO, vbBoolean, RW, False, "Persist Security Info"
        .frAdd ucsPsDbInit, DBPROP_AUTH_USERID, vbString, RW, vbNullString, "User ID"
        .frAdd ucsPsDbInit, DBPROP_INIT_DATASOURCE, vbString, RW, vbNullString, "Data Source"
        .frAdd ucsPsDbInit, DBPROP_INIT_HWND, vbLong, RW, 0&, "Window Handle"
        .frAdd ucsPsDbInit, DBPROP_INIT_MODE, vbLong, RW, CLng(DB_MODE_READWRITE), "Mode"
        .frAdd ucsPsDbInit, DBPROP_INIT_PROMPT, vbInteger, RW, CInt(DBPROMPT_NOPROMPT), "Prompt"
        .frAdd ucsPsDbInit, DBPROP_INIT_TIMEOUT, vbLong, RW, 0&, "Connect Timeout"
        .frAdd ucsPsDbInit, DBPROP_INIT_PROVIDERSTRING, vbString, RW, vbNullString, "Extended Properties"
        .frAdd ucsPsDbInit, DBPROP_INIT_LCID, vbLong, RW, 0&, "Locale Identifier"
        .frAdd ucsPsDbInit, DBPROP_INIT_OLEDBSERVICES, vbLong, RW, 0&, "OLE DB Services"
        .frAdd ucsPsDbInit, DBPROP_INIT_GENERALTIMEOUT, vbLong, RW, 0&, "General Timeout"
        '--- DATASOURCE
        .frAdd ucsPsDataSource, DBPROP_CURRENTCATALOG, vbString, RW, "main", "Current Catalog"
        .frAdd ucsPsDataSource, DBPROP_MULTIPLECONNECTIONS, vbBoolean, RW, False, "Multiple Connections"
        .frAdd ucsPsDataSource, DBPROP_RESETDATASOURCE, vbLong, RW, 0&, "Reset Datasource"
        '--- DATASOURCEINFO
        .frAdd ucsPsDataSourceInfo, DBPROP_ACTIVESESSIONS, vbLong, RO, 0&, "Active Sessions"
        .frAdd ucsPsDataSourceInfo, DBPROP_ASYNCTXNABORT, vbBoolean, RO, False, "Asynchable Abort"
        .frAdd ucsPsDataSourceInfo, DBPROP_ASYNCTXNCOMMIT, vbBoolean, RO, False, "Asynchable Commit"
        .frAdd ucsPsDataSourceInfo, DBPROP_BYREFACCESSORS, vbBoolean, RO, False, "Pass By Ref Accessors"
        .frAdd ucsPsDataSourceInfo, DBPROP_CATALOGLOCATION, vbLong, RO, CLng(DBPROPVAL_CL_START), "Catalog Location"
        .frAdd ucsPsDataSourceInfo, DBPROP_CATALOGTERM, vbString, RO, "Database", "Catalog Term"
        .frAdd ucsPsDataSourceInfo, DBPROP_CATALOGUSAGE, vbLong, RO, 0&, "Catalog Usage"
        .frAdd ucsPsDataSourceInfo, DBPROP_COLUMNDEFINITION, vbLong, RO, CLng(DBPROPVAL_CD_NOTNULL), "Column Definition"
        .frAdd ucsPsDataSourceInfo, DBPROP_CONCATNULLBEHAVIOR, vbLong, RO, CLng(DBPROPVAL_CB_NULL), "NULL Concatenation Behavior"
        .frAdd ucsPsDataSourceInfo, DBPROP_CONNECTIONSTATUS, vbLong, RO, CLng(DBPROPVAL_CS_INITIALIZED), "Connection Status"
        .frAdd ucsPsDataSourceInfo, DBPROP_DATASOURCENAME, vbString, RO, vbNullString, "Data Source Name"
        .frAdd ucsPsDataSourceInfo, DBPROP_DATASOURCEREADONLY, vbBoolean, RO, False, "Read-Only Data Source"
        .frAdd ucsPsDataSourceInfo, DBPROP_DATASOURCE_TYPE, vbLong, RO, CLng(DBPROPVAL_DST_TDP), "Data Source Type"
        .frAdd ucsPsDataSourceInfo, DBPROP_DBMSNAME, vbString, RO, "SQLite", "DBMS Name"
        .frAdd ucsPsDataSourceInfo, DBPROP_DBMSVER, vbString, RO, vbNullString, "DBMS Version"
        .frAdd ucsPsDataSourceInfo, DBPROP_DSOTHREADMODEL, vbLong, RO, CLng(DBPROPVAL_RT_APTMTTHREAD), "Data Source Object Threading Model"
        .frAdd ucsPsDataSourceInfo, DBPROP_GROUPBY, vbLong, RO, CLng(DBPROPVAL_GB_CONTAINS_SELECT), "GROUP BY Support"
        .frAdd ucsPsDataSourceInfo, DBPROP_HETEROGENEOUSTABLES, vbLong, RO, 0&, "Heterogeneous Table Support"
        .frAdd ucsPsDataSourceInfo, DBPROP_IDENTIFIERCASE, vbLong, RO, CLng(DBPROPVAL_IC_MIXED), "Identifier Case Sensitivity"
        .frAdd ucsPsDataSourceInfo, DBPROP_MAXINDEXSIZE, vbLong, RO, 0&, "Maximum Index Size"
        .frAdd ucsPsDataSourceInfo, DBPROP_MAXROWSIZE, vbLong, RO, 0&, "Maximum Row Size"
        .frAdd ucsPsDataSourceInfo, DBPROP_MAXROWSIZEINCLUDESBLOB, vbBoolean, RO, True, "Maximum Row Size Includes BLOB"
        .frAdd ucsPsDataSourceInfo, DBPROP_MAXTABLESINSELECT, vbLong, RO, 0&, "Maximum Tables in SELECT"
        .frAdd ucsPsDataSourceInfo, DBPROP_MULTIPLEPARAMSETS, vbBoolean, RO, False, "Multiple Parameter Sets"
        .frAdd ucsPsDataSourceInfo, DBPROP_MULTIPLERESULTS, vbLong, RO, CLng(DBPROPVAL_MR_NOTSUPPORTED), "Multiple Results"
        .frAdd ucsPsDataSourceInfo, DBPROP_MULTIPLESTORAGEOBJECTS, vbBoolean, RO, False, "Multiple Storage Objects"
        .frAdd ucsPsDataSourceInfo, DBPROP_MULTITABLEUPDATE, vbBoolean, RO, False, "Multi-Table Update"
        .frAdd ucsPsDataSourceInfo, DBPROP_NULLCOLLATION, vbLong, RO, CLng(DBPROPVAL_NC_LOW), "NULL Collation Order"
        .frAdd ucsPsDataSourceInfo, DBPROP_OLEOBJECTS, vbLong, RO, CLng(DBPROPVAL_OO_BLOB), "OLE Object Support"
        .frAdd ucsPsDataSourceInfo, DBPROP_OPENROWSETSUPPORT, vbLong, RO, CLng(DBPROPVAL_ORS_TABLE), "Open Rowset Support"
        .frAdd ucsPsDataSourceInfo, DBPROP_ORDERBYCOLUMNSINSELECT, vbBoolean, RO, False, "ORDER BY Columns in Select List"
        .frAdd ucsPsDataSourceInfo, DBPROP_OUTPUTPARAMETERAVAILABILITY, vbLong, RO, CLng(DBPROPVAL_OA_NOTSUPPORTED), "Output Parameter Availability"
        .frAdd ucsPsDataSourceInfo, DBPROP_PERSISTENTIDTYPE, vbLong, RO, CLng(DBPROPVAL_PT_NAME), "Persistent ID Type"
        .frAdd ucsPsDataSourceInfo, DBPROP_PREPAREABORTBEHAVIOR, vbLong, RO, CLng(DBPROPVAL_CB_PRESERVE), "Prepare Abort Behavior"
        .frAdd ucsPsDataSourceInfo, DBPROP_PREPARECOMMITBEHAVIOR, vbLong, RO, CLng(DBPROPVAL_CB_PRESERVE), "Prepare Commit Behavior"
        .frAdd ucsPsDataSourceInfo, DBPROP_PROCEDURETERM, vbString, RO, "Procedure", "Procedure Term"
        .frAdd ucsPsDataSourceInfo, DBPROP_PROVIDERFRIENDLYNAME, vbString, RO, STR_PROVIDER_FRIENDLY_NAME, "Provider Friendly Name"
        .frAdd ucsPsDataSourceInfo, DBPROP_PROVIDERNAME, vbString, RO, STR_PROVIDER_NAME, "Provider Name"
        .frAdd ucsPsDataSourceInfo, DBPROP_PROVIDEROLEDBVER, vbString, RO, "02.70", "OLE DB Version"
        .frAdd ucsPsDataSourceInfo, DBPROP_PROVIDERVER, vbString, RO, STR_PROVIDER_VERSION, "Provider Version"
        .frAdd ucsPsDataSourceInfo, DBPROP_QUOTEDIDENTIFIERCASE, vbLong, RO, CLng(DBPROPVAL_IC_MIXED), "Quoted Identifier Sensitivity"
        .frAdd ucsPsDataSourceInfo, DBPROP_ROWSETCONVERSIONSONCOMMAND, vbBoolean, RO, True, "Rowset Conversions on Command"
        .frAdd ucsPsDataSourceInfo, DBPROP_SCHEMATERM, vbString, RO, "Schema", "Schema Term"
        .frAdd ucsPsDataSourceInfo, DBPROP_SCHEMAUSAGE, vbLong, RO, 0&, "Schema Usage"
        .frAdd ucsPsDataSourceInfo, DBPROP_SQLSUPPORT, vbLong, RO, CLng(DBPROPVAL_SQL_ODBC_CORE), "SQL Support"
        .frAdd ucsPsDataSourceInfo, DBPROP_STRUCTUREDSTORAGE, vbLong, RO, 0&, "Structured Storage"
        .frAdd ucsPsDataSourceInfo, DBPROP_SUBQUERIES, vbLong, RO, CLng(DBPROPVAL_SQ_CORRELATEDSUBQUERIES Or DBPROPVAL_SQ_EXISTS Or DBPROPVAL_SQ_IN), "Subquery Support"
        .frAdd ucsPsDataSourceInfo, DBPROP_SUPPORTEDTXNDDL, vbLong, RO, CLng(DBPROPVAL_TC_ALL), "Transaction DDL"
        .frAdd ucsPsDataSourceInfo, DBPROP_SUPPORTEDTXNISOLEVELS, vbLong, RO, ISOLATIONLEVEL_READUNCOMMITTED Or ISOLATIONLEVEL_READCOMMITTED Or ISOLATIONLEVEL_REPEATABLEREAD Or ISOLATIONLEVEL_SERIALIZABLE, "Isolation Levels"
        .frAdd ucsPsDataSourceInfo, DBPROP_SUPPORTEDTXNISORETAIN, vbLong, RO, 0&, "Isolation Retention"
        .frAdd ucsPsDataSourceInfo, DBPROP_TABLETERM, vbString, RO, "Table", "Table Term"
        .frAdd ucsPsDataSourceInfo, DBPROP_USERNAME, vbString, RO, vbNullString, "User Name"
        .frAdd ucsPsDataSourceInfo, DBPROP_ALTERCOLUMN, vbLong, RO, 0&, "Alter Column Support"
        .frAdd ucsPsOsqDataSourceInfo, DBPROP_OSQ_DBHANDLE, VarType(NULL_PTR), RO, NULL_PTR, "Database Handle"
    End With
End Sub

Public Sub InitSessionProps(oProps As cOsqProperties)
    With oProps
        .frAdd ucsPsSession, DBPROP_SESS_AUTOCOMMITISOLEVELS, vbLong, DBPROPFLAGS_READ Or DBPROPFLAGS_WRITE, ISOLATIONLEVEL_SERIALIZABLE, "Autocommit Isolation Levels"
    End With
End Sub

Public Sub InitRowsetProps(oProps As cOsqProperties)
    Const RW            As Long = DBPROPFLAGS_READ Or DBPROPFLAGS_WRITE
    Const NP_ALL        As Long = DBPROPVAL_NP_OKTODO Or DBPROPVAL_NP_ABOUTTODO Or DBPROPVAL_NP_SYNCHAFTER Or DBPROPVAL_NP_FAILEDTODO Or DBPROPVAL_NP_DIDEVENT

    With oProps
        .frAdd ucsPsRowset, DBPROP_ABORTPRESERVE, vbBoolean, RW, True, "Preserve on Abort"
        .frAdd ucsPsRowset, DBPROP_ACCESSORDER, vbLong, RW, 2&, "Access Order"
        .frAdd ucsPsRowset, DBPROP_APPENDONLY, vbBoolean, RW, False, "Append-Only Rowset"
        .frAdd ucsPsRowset, DBPROP_BLOCKINGSTORAGEOBJECTS, vbBoolean, RW, False, "Blocking Storage Objects"
        .frAdd ucsPsRowset, DBPROP_BOOKMARKINFO, vbLong, RW, 0&, "Bookmark Information"
        .frAdd ucsPsRowset, DBPROP_BOOKMARKS, vbBoolean, RW, False, "Use Bookmarks"
        .frAdd ucsPsRowset, DBPROP_BOOKMARKSKIPPED, vbBoolean, RW, False, "Skip Deleted Bookmarks"
        .frAdd ucsPsRowset, DBPROP_BOOKMARKTYPE, vbLong, RW, CLng(DBPROPVAL_BMK_NUMERIC), "Bookmark Type"
        .frAdd ucsPsRowset, DBPROP_CACHEDEFERRED, vbBoolean, RW, False, "Cache Deferred Columns"
        .frAdd ucsPsRowset, DBPROP_CANFETCHBACKWARDS, vbBoolean, RW, False, "Fetch Backwards"
        .frAdd ucsPsRowset, DBPROP_CANHOLDROWS, vbBoolean, RW, False, "Hold Rows"
        .frAdd ucsPsRowset, DBPROP_CANSCROLLBACKWARDS, vbBoolean, RW, False, "Scroll Backwards"
        .frAdd ucsPsRowset, DBPROP_CHANGEINSERTEDROWS, vbBoolean, RW, False, "Change Inserted Rows"
        .frAdd ucsPsRowset, DBPROP_COLUMNRESTRICT, vbBoolean, RW, False, "Column Privileges"
        .frAdd ucsPsRowset, DBPROP_COMMANDTIMEOUT, vbLong, RW, 0&, "Command Time Out"
        .frAdd ucsPsRowset, DBPROP_COMMITPRESERVE, vbBoolean, RW, True, "Preserve on Commit"
        .frAdd ucsPsRowset, DBPROP_DEFERRED, vbBoolean, RW, False, "Defer Column"
        .frAdd ucsPsRowset, DBPROP_DELAYSTORAGEOBJECTS, vbBoolean, RW, False, "Delay Storage Object Updates"
        .frAdd ucsPsRowset, DBPROP_HIDDENCOLUMNS, vbLong, DBPROPFLAGS_READ, 0&, "Hidden Columns"
        .frAdd ucsPsRowset, DBPROP_IAccessor, vbBoolean, RW, True, "IAccessor"
        .frAdd ucsPsRowset, DBPROP_IChapteredRowset, vbBoolean, RW, False, "IChapteredRowset"
        .frAdd ucsPsRowset, DBPROP_IColumnsInfo, vbBoolean, RW, True, "IColumnsInfo"
        .frAdd ucsPsRowset, DBPROP_IColumnsRowset, vbBoolean, RW, False, "IColumnsRowset"
        .frAdd ucsPsRowset, DBPROP_IConnectionPointContainer, vbBoolean, RW, False, "IConnectionPointContainer"
        .frAdd ucsPsRowset, DBPROP_IConvertType, vbBoolean, RW, True, "IConvertType"
        .frAdd ucsPsRowset, DBPROP_ILockBytes, vbBoolean, RW, False, "ILockBytes"
        .frAdd ucsPsRowset, DBPROP_IMMOBILEROWS, vbBoolean, RW, True, "Immobile Rows"
        .frAdd ucsPsRowset, DBPROP_IMultipleResults, vbBoolean, RW, False, "IMultipleResults"
        .frAdd ucsPsRowset, DBPROP_IRowset, vbBoolean, RW, True, "IRowset"
        .frAdd ucsPsRowset, DBPROP_IRowsetBookmark, vbBoolean, RW, False, "IRowsetBookmark"
        .frAdd ucsPsRowset, DBPROP_IRowsetChange, vbBoolean, RW, False, "IRowsetChange"
        .frAdd ucsPsRowset, DBPROP_IRowsetCurrentIndex, vbBoolean, RW, False, "IRowsetCurrentIndex"
        .frAdd ucsPsRowset, DBPROP_IRowsetFind, vbBoolean, RW, False, "IRowsetFind"
        .frAdd ucsPsRowset, DBPROP_IRowsetIdentity, vbBoolean, RW, False, "IRowsetIdentity"
        .frAdd ucsPsRowset, DBPROP_IRowsetIndex, vbBoolean, RW, False, "IRowsetIndex"
        .frAdd ucsPsRowset, DBPROP_IRowsetInfo, vbBoolean, RW, True, "IRowsetInfo"
        .frAdd ucsPsRowset, DBPROP_IRowsetLocate, vbBoolean, RW, False, "IRowsetLocate"
        .frAdd ucsPsRowset, DBPROP_IRowsetRefresh, vbBoolean, RW, False, "IRowsetRefresh"
        .frAdd ucsPsRowset, DBPROP_IRowsetResynch, vbBoolean, RW, False, "IRowsetResynch"
        .frAdd ucsPsRowset, DBPROP_IRowsetScroll, vbBoolean, RW, False, "IRowsetScroll"
        .frAdd ucsPsRowset, DBPROP_IRowsetUpdate, vbBoolean, RW, False, "IRowsetUpdate"
        .frAdd ucsPsRowset, DBPROP_IRowsetView, vbBoolean, RW, False, "IRowsetView"
        .frAdd ucsPsRowset, DBPROP_ISequentialStream, vbBoolean, RW, False, "ISequentialStream"
        .frAdd ucsPsRowset, DBPROP_IStorage, vbBoolean, RW, False, "IStorage"
        .frAdd ucsPsRowset, DBPROP_IStream, vbBoolean, RW, False, "IStream"
        .frAdd ucsPsRowset, DBPROP_ISupportErrorInfo, vbBoolean, RW, True, "ISupportErrorInfo"
        .frAdd ucsPsRowset, DBPROP_LITERALBOOKMARKS, vbBoolean, RW, False, "Literal Bookmarks"
        .frAdd ucsPsRowset, DBPROP_LITERALIDENTITY, vbBoolean, RW, True, "Literal Row Identity"
        .frAdd ucsPsRowset, DBPROP_LOCKMODE, vbLong, RW, CLng(DBPROPVAL_LM_NONE), "Lock Mode"
        .frAdd ucsPsRowset, DBPROP_MAXOPENROWS, vbLong, RW, 0&, "Maximum Open Rows"
        .frAdd ucsPsRowset, DBPROP_MAXPENDINGROWS, vbLong, RW, 0&, "Maximum Pending Rows"
        .frAdd ucsPsRowset, DBPROP_MAXROWS, vbLong, RW, 0&, "Maximum Rows"
        .frAdd ucsPsRowset, DBPROP_MAYWRITECOLUMN, vbBoolean, RW, False, "Column Writable"
        .frAdd ucsPsRowset, DBPROP_MEMORYUSAGE, vbLong, RW, 0&, "Memory Usage"
        .frAdd ucsPsRowset, DBPROP_NOTIFICATIONGRANULARITY, vbLong, RW, CLng(DBPROPVAL_NT_MULTIPLEROWS), "Notification Granularity"
        .frAdd ucsPsRowset, DBPROP_NOTIFICATIONPHASES, vbLong, RW, NP_ALL, "Notification Phases"
        .frAdd ucsPsRowset, DBPROP_NOTIFYCOLUMNSET, vbLong, RW, NP_ALL, "Column Set Notification"
        .frAdd ucsPsRowset, DBPROP_NOTIFYROWDELETE, vbLong, RW, NP_ALL, "Row Delete Notification"
        .frAdd ucsPsRowset, DBPROP_NOTIFYROWFIRSTCHANGE, vbLong, RW, NP_ALL, "Row First Change Notification"
        .frAdd ucsPsRowset, DBPROP_NOTIFYROWINSERT, vbLong, RW, NP_ALL, "Row Insert Notification"
        .frAdd ucsPsRowset, DBPROP_NOTIFYROWRESYNCH, vbLong, RW, NP_ALL, "Row Resynchronization Notification"
        .frAdd ucsPsRowset, DBPROP_NOTIFYROWSETCHANGED, vbLong, RW, NP_ALL, "Rowset Change Notification"
        .frAdd ucsPsRowset, DBPROP_NOTIFYROWSETFETCHPOSITIONCHANGE, vbLong, RW, NP_ALL, "Rowset Fetch Position Change Notification"
        .frAdd ucsPsRowset, DBPROP_NOTIFYROWSETRELEASE, vbLong, RW, NP_ALL, "Rowset Release Notification"
        .frAdd ucsPsRowset, DBPROP_NOTIFYROWUNDOCHANGE, vbLong, RW, NP_ALL, "Row Undo Change Notification"
        .frAdd ucsPsRowset, DBPROP_NOTIFYROWUNDODELETE, vbLong, RW, NP_ALL, "Row Undo Delete Notification"
        .frAdd ucsPsRowset, DBPROP_NOTIFYROWUNDOINSERT, vbLong, RW, NP_ALL, "Row Undo Insert Notification"
        .frAdd ucsPsRowset, DBPROP_NOTIFYROWUPDATE, vbLong, RW, NP_ALL, "Row Update Notification"
        .frAdd ucsPsRowset, DBPROP_ORDEREDBOOKMARKS, vbBoolean, RW, False, "Bookmarks Ordered"
        .frAdd ucsPsRowset, DBPROP_OTHERINSERT, vbBoolean, RW, False, "Others' Inserts Visible"
        .frAdd ucsPsRowset, DBPROP_OTHERUPDATEDELETE, vbBoolean, RW, False, "Others' Changes Visible"
        .frAdd ucsPsRowset, DBPROP_OWNINSERT, vbBoolean, RW, False, "Own Inserts Visible"
        .frAdd ucsPsRowset, DBPROP_OWNUPDATEDELETE, vbBoolean, RW, False, "Own Changes Visible"
        .frAdd ucsPsRowset, DBPROP_QUICKRESTART, vbBoolean, RW, False, "Quick Restart"
        .frAdd ucsPsRowset, DBPROP_REENTRANTEVENTS, vbBoolean, RW, False, "Reentrant Events"
        .frAdd ucsPsRowset, DBPROP_REMOVEDELETED, vbBoolean, RW, False, "Remove Deleted Rows"
        .frAdd ucsPsRowset, DBPROP_REPORTMULTIPLECHANGES, vbBoolean, RW, False, "Report Multiple Changes"
        .frAdd ucsPsRowset, DBPROP_RETURNPENDINGINSERTS, vbBoolean, RW, False, "Return Pending Inserts"
        .frAdd ucsPsRowset, DBPROP_ROWRESTRICT, vbBoolean, RW, False, "Row Privileges"
        .frAdd ucsPsRowset, DBPROP_ROWSET_ASYNCH, vbLong, RW, 0&, "Asynchronous Rowset Processing"
        .frAdd ucsPsRowset, DBPROP_ROWTHREADMODEL, vbLong, RW, CLng(DBPROPVAL_RT_APTMTTHREAD), "Row Threading Model"
        .frAdd ucsPsRowset, DBPROP_SERVERCURSOR, vbBoolean, RW, True, "Server Cursor"
        .frAdd ucsPsRowset, DBPROP_SERVERDATAONINSERT, vbBoolean, RW, False, "Server Data on Insert"
        .frAdd ucsPsRowset, DBPROP_STRONGIDENTITY, vbBoolean, RW, False, "Strong Row Identity"
        .frAdd ucsPsRowset, DBPROP_TRANSACTEDOBJECT, vbBoolean, RW, False, "Objects Transacted"
        .frAdd ucsPsRowset, DBPROP_UNIQUEROWS, vbBoolean, RW, False, "Unique Rows"
        .frAdd ucsPsRowset, DBPROP_UPDATABILITY, vbLong, RW, 0&, "Updatability"
        .frAdd ucsPsOsqRowset, DBPROP_OSQ_DROPTABLE, vbBoolean, RW, False, "Drop Table On Release"
    End With
End Sub

Private Sub pvInit()
    If m_bInit Then
        Exit Sub
    End If
    m_bInit = True
    m_aSetGuid(ucsPsDbInit) = GuidFromString(STR_DBPROPSET_DBINIT)
    m_aSetGuid(ucsPsDataSource) = GuidFromString(STR_DBPROPSET_DATASOURCE)
    m_aSetGuid(ucsPsDataSourceInfo) = GuidFromString(STR_DBPROPSET_DATASOURCEINFO)
    m_aSetGuid(ucsPsSession) = GuidFromString(STR_DBPROPSET_SESSION)
    m_aSetGuid(ucsPsRowset) = GuidFromString(STR_DBPROPSET_ROWSET)
    m_aSetGuid(ucsPsOsqDataSourceInfo) = GuidFromString(STR_DBPROPSET_OSQDATASOURCEINFO)
    m_aSetGuid(ucsPsOsqRowset) = GuidFromString(STR_DBPROPSET_OSQROWSET)
    m_aSetAllGuid(ucsPsDbInit) = GuidFromString(STR_DBPROPSET_DBINITALL)
    m_aSetAllGuid(ucsPsDataSource) = GuidFromString(STR_DBPROPSET_DATASOURCEALL)
    m_aSetAllGuid(ucsPsDataSourceInfo) = GuidFromString(STR_DBPROPSET_DATASOURCEINFOALL)
    m_aSetAllGuid(ucsPsSession) = GuidFromString(STR_DBPROPSET_SESSIONALL)
    m_aSetAllGuid(ucsPsRowset) = GuidFromString(STR_DBPROPSET_ROWSETALL)
    m_aSetAllGuid(ucsPsOsqDataSourceInfo) = GuidFromString(STR_DBPROPSET_DATASOURCEINFOALL)
    m_aSetAllGuid(ucsPsOsqRowset) = GuidFromString(STR_DBPROPSET_ROWSETALL)
    m_aSetFlags(ucsPsDbInit) = DBPROPFLAGS_DBINIT
    m_aSetFlags(ucsPsDataSource) = DBPROPFLAGS_DATASOURCE
    m_aSetFlags(ucsPsDataSourceInfo) = DBPROPFLAGS_DATASOURCEINFO
    m_aSetFlags(ucsPsSession) = DBPROPFLAGS_SESSION
    m_aSetFlags(ucsPsRowset) = DBPROPFLAGS_ROWSET
    m_aSetFlags(ucsPsOsqDataSourceInfo) = DBPROPFLAGS_DATASOURCEINFO
    m_aSetFlags(ucsPsOsqRowset) = DBPROPFLAGS_ROWSET
    m_uPropertiesInError = GuidFromString(STR_DBPROPSET_PROPERTIESINERROR)
End Sub
