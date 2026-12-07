Attribute VB_Name = "mdOsqSchema"
'=========================================================================
'
' OledbSqlite
' Schema rowsets of IDBSchemaRowset (TABLES, COLUMNS, PRIMARY_KEYS, INDEXES) built
' from the SQLite catalog as static rowsets
'
' The catalog is NULL and the schema is SQLite's database name (main and
' attached ones, not temp). Every restriction is supported and compared
' as case-insensitive text. COLUMNS types follow the rowset rules
' (InitColumnType), nullability and defaults come from pragma_table_info.
' INDEXES come from pragma_index_list and pragma_index_xinfo, key columns
' only. An INTEGER PRIMARY KEY is the rowid itself and shows as index
' "PRIMARY KEY", CLUSTERED. Unsupported schemas return E_INVALIDARG.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "mdOsqSchema"

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_VARIANT_SIZE          As Long = 16
Private Const LNG_GUID_SIZE             As Long = 16

Private Type UcsOsqSchemaRows
    Columns()                   As UcsOsqColumn
    ColumnCount                 As Long
    Values()                    As Variant
    RowCount                    As Long
End Type

'=========================================================================
' Error management
'=========================================================================

Private Sub RaiseError(sFunction As String)
    PopRaiseError PushError, STR_MODULE_NAME, sFunction
End Sub

'=========================================================================
' Functions
'=========================================================================

'--- IDBSchemaRowset::GetSchemas, every restriction of the supported schemas works
Public Function GetSchemaList(ByVal lCountPtr As LongPtr, ByVal lSchemasPtr As LongPtr, ByVal lRestrictionsPtr As LongPtr) As Long
    Dim vSchemas        As Variant
    Dim lCount          As Long
    Dim lGuidsPtr       As LongPtr
    Dim lMasksPtr       As LongPtr
    Dim lIdx            As Long
    Dim uGuid           As VBGUID

    If lCountPtr = NULL_PTR Or lSchemasPtr = NULL_PTR Or lRestrictionsPtr = NULL_PTR Then
        GetSchemaList = E_INVALIDARG
        Exit Function
    End If
    vSchemas = Array(STR_DBSCHEMA_TABLES, STR_DBSCHEMA_COLUMNS, STR_DBSCHEMA_PRIMARY_KEYS, STR_DBSCHEMA_INDEXES)
    lCount = UBound(vSchemas) + 1
    lGuidsPtr = AllocMem(lCount * LNG_GUID_SIZE)
    lMasksPtr = AllocMem(lCount * 4)
    For lIdx = 0 To lCount - 1
        uGuid = GuidFromString(CStr(vSchemas(lIdx)))
        Call CopyMemory(ByVal lGuidsPtr + lIdx * LNG_GUID_SIZE, uGuid, LNG_GUID_SIZE)
        Call PokeLong(lMasksPtr + lIdx * 4, 2 ^ pvGetRestrictionCount(uGuid) - 1)
    Next
    Call PokeLong(lCountPtr, lCount)
    Call PokePtr(lSchemasPtr, lGuidsPtr)
    Call PokePtr(lRestrictionsPtr, lMasksPtr)
End Function

'--- IDBSchemaRowset::GetRowset, restrictions are VARIANTs (VT_EMPTY for none) compared as text
Public Function OpenSchemaRowset(oSession As cOsqSession, uSchema As VBGUID, ByVal lRestrictionCount As Long, ByVal lRestrictionsPtr As LongPtr, oRowset As cOsqRowset) As Long
    Dim lMaxCount       As Long
    Dim aRestrictions() As Variant
    Dim lIdx            As Long
    Dim uRows           As UcsOsqSchemaRows

    lMaxCount = pvGetRestrictionCount(uSchema)
    If lMaxCount = 0 Or lRestrictionCount < 0 Or lRestrictionCount > lMaxCount Then
        OpenSchemaRowset = E_INVALIDARG
        Exit Function
    End If
    ReDim aRestrictions(0 To lMaxCount - 1) As Variant
    For lIdx = 0 To lRestrictionCount - 1
        Call VariantCopy(aRestrictions(lIdx), ByVal lRestrictionsPtr + lIdx * LNG_VARIANT_SIZE)
    Next
    If IsEqualGuid(uSchema, GuidFromString(STR_DBSCHEMA_TABLES)) Then
        pvBuildTables oSession.frDbHandle, aRestrictions, uRows
    ElseIf IsEqualGuid(uSchema, GuidFromString(STR_DBSCHEMA_COLUMNS)) Then
        pvBuildColumns oSession, aRestrictions, uRows
    ElseIf IsEqualGuid(uSchema, GuidFromString(STR_DBSCHEMA_PRIMARY_KEYS)) Then
        pvBuildPrimaryKeys oSession.frDbHandle, aRestrictions, uRows
    Else
        pvBuildIndexes oSession.frDbHandle, aRestrictions, uRows
    End If
    Set oRowset = New cOsqRowset
    oRowset.frInitStatic oSession, uRows.Columns, uRows.Values, uRows.RowCount
End Function

'--- all restrictions of a supported schema work, 0 for unknown schemas
Private Function pvGetRestrictionCount(uSchema As VBGUID) As Long
    If IsEqualGuid(uSchema, GuidFromString(STR_DBSCHEMA_TABLES)) Then
        pvGetRestrictionCount = 4
    ElseIf IsEqualGuid(uSchema, GuidFromString(STR_DBSCHEMA_COLUMNS)) Then
        pvGetRestrictionCount = 4
    ElseIf IsEqualGuid(uSchema, GuidFromString(STR_DBSCHEMA_PRIMARY_KEYS)) Then
        pvGetRestrictionCount = 3
    ElseIf IsEqualGuid(uSchema, GuidFromString(STR_DBSCHEMA_INDEXES)) Then
        pvGetRestrictionCount = 5
    End If
End Function

'--- restrictions: TABLE_CATALOG, TABLE_SCHEMA, TABLE_NAME, TABLE_TYPE
Private Sub pvBuildTables(ByVal hDb As LongPtr, aRestrictions() As Variant, uRows As UcsOsqSchemaRows)
    Dim vTable          As Variant

    pvDefineColumns uRows, Array("TABLE_CATALOG", DBTYPE_WSTR, "TABLE_SCHEMA", DBTYPE_WSTR, "TABLE_NAME", DBTYPE_WSTR, "TABLE_TYPE", DBTYPE_WSTR, _
        "TABLE_GUID", DBTYPE_GUID, "DESCRIPTION", DBTYPE_WSTR, "TABLE_PROPID", DBTYPE_UI4, "DATE_CREATED", DBTYPE_DATE, "DATE_MODIFIED", DBTYPE_DATE)
    For Each vTable In pvGetTableList(hDb)
        If pvMatchesTable(aRestrictions, vTable) And pvMatches(aRestrictions(3), vTable(2)) Then
            pvAddRow uRows, Array(Null, vTable(0), vTable(1), vTable(2))
        End If
    Next
End Sub

'--- restrictions: TABLE_CATALOG, TABLE_SCHEMA, TABLE_NAME, COLUMN_NAME
Private Sub pvBuildColumns(oSession As cOsqSession, aRestrictions() As Variant, uRows As UcsOsqSchemaRows)
    Const FUNC_NAME     As String = "pvBuildColumns"
    Dim hDb             As LongPtr
    Dim lTextSize       As Long
    Dim vTable          As Variant
    Dim hStmt           As LongPtr
    Dim sName           As String
    Dim uCol            As UcsOsqColumn
    Dim vDefault        As Variant
    Dim bNullable       As Boolean
    Dim lFlags          As Long
    Dim vDetails        As Variant

    On Error GoTo EH
    hDb = oSession.frDbHandle
    lTextSize = oSession.frDataSource.frTextColumnSize
    pvDefineColumns uRows, Array("TABLE_CATALOG", DBTYPE_WSTR, "TABLE_SCHEMA", DBTYPE_WSTR, "TABLE_NAME", DBTYPE_WSTR, "COLUMN_NAME", DBTYPE_WSTR, _
        "COLUMN_GUID", DBTYPE_GUID, "COLUMN_PROPID", DBTYPE_UI4, "ORDINAL_POSITION", DBTYPE_UI4, "COLUMN_HASDEFAULT", DBTYPE_BOOL, _
        "COLUMN_DEFAULT", DBTYPE_WSTR, "COLUMN_FLAGS", DBTYPE_UI4, "IS_NULLABLE", DBTYPE_BOOL, "DATA_TYPE", DBTYPE_UI2, "TYPE_GUID", DBTYPE_GUID, _
        "CHARACTER_MAXIMUM_LENGTH", DBTYPE_UI4, "CHARACTER_OCTET_LENGTH", DBTYPE_UI4, "NUMERIC_PRECISION", DBTYPE_UI2, "NUMERIC_SCALE", DBTYPE_I2, _
        "DATETIME_PRECISION", DBTYPE_UI4, "CHARACTER_SET_CATALOG", DBTYPE_WSTR, "CHARACTER_SET_SCHEMA", DBTYPE_WSTR, "CHARACTER_SET_NAME", DBTYPE_WSTR, _
        "COLLATION_CATALOG", DBTYPE_WSTR, "COLLATION_SCHEMA", DBTYPE_WSTR, "COLLATION_NAME", DBTYPE_WSTR, "DOMAIN_CATALOG", DBTYPE_WSTR, _
        "DOMAIN_SCHEMA", DBTYPE_WSTR, "DOMAIN_NAME", DBTYPE_WSTR, "DESCRIPTION", DBTYPE_WSTR)
    For Each vTable In pvGetTableList(hDb)
        If pvMatchesTable(aRestrictions, vTable) Then
            hStmt = SqlitePrepare(hDb, "SELECT cid, name, type, ""notnull"", dflt_value FROM pragma_table_info(" & QuoteString(CStr(vTable(1))) & ", " & QuoteString(CStr(vTable(0))) & ")")
            Do While SqliteStep(hDb, hStmt)
                sName = SqliteColumnText(hStmt, 1)
                If pvMatches(aRestrictions(3), sName) Then
                    uCol.DeclType = SqliteColumnText(hStmt, 2)
                    InitColumnType uCol, 0, lTextSize, IntegerAsBigInt:=oSession.frDataSource.frIntegerAsBigInt
                    vDefault = SqliteColumnValue(hStmt, 4)
                    bNullable = (SqliteColumnValue(hStmt, 3) = 0)
                    lFlags = uCol.Flags
                    If Not bNullable Then
                        lFlags = lFlags And Not (DBCOLUMNFLAGS_ISNULLABLE Or DBCOLUMNFLAGS_MAYBENULL)
                    End If
                    vDetails = pvGetTypeDetails(uCol)
                    pvAddRow uRows, Array(Null, vTable(0), vTable(1), sName, Null, Null, SqliteColumnValue(hStmt, 0) + 1, Not IsNull(vDefault), vDefault, _
                        lFlags, bNullable, uCol.DbType, Null, vDetails(0), vDetails(1), vDetails(2), vDetails(3), vDetails(4))
                End If
            Loop
            SqliteFinalize hStmt
        End If
    Next
    Exit Sub
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Sub

'--- restrictions: TABLE_CATALOG, TABLE_SCHEMA, TABLE_NAME
Private Sub pvBuildPrimaryKeys(ByVal hDb As LongPtr, aRestrictions() As Variant, uRows As UcsOsqSchemaRows)
    Const FUNC_NAME     As String = "pvBuildPrimaryKeys"
    Dim vTable          As Variant
    Dim hStmt           As LongPtr

    On Error GoTo EH
    pvDefineColumns uRows, Array("TABLE_CATALOG", DBTYPE_WSTR, "TABLE_SCHEMA", DBTYPE_WSTR, "TABLE_NAME", DBTYPE_WSTR, "COLUMN_NAME", DBTYPE_WSTR, _
        "COLUMN_GUID", DBTYPE_GUID, "COLUMN_PROPID", DBTYPE_UI4, "ORDINAL", DBTYPE_UI4, "PK_NAME", DBTYPE_WSTR)
    For Each vTable In pvGetTableList(hDb)
        If vTable(2) <> "VIEW" And pvMatchesTable(aRestrictions, vTable) Then
            hStmt = SqlitePrepare(hDb, "SELECT name, pk FROM pragma_table_info(" & QuoteString(CStr(vTable(1))) & ", " & QuoteString(CStr(vTable(0))) & ") WHERE pk > 0 ORDER BY pk")
            Do While SqliteStep(hDb, hStmt)
                pvAddRow uRows, Array(Null, vTable(0), vTable(1), SqliteColumnText(hStmt, 0), Null, Null, SqliteColumnValue(hStmt, 1))
            Loop
            SqliteFinalize hStmt
        End If
    Next
    Exit Sub
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Sub

'--- restrictions: TABLE_CATALOG, TABLE_SCHEMA, INDEX_NAME, TYPE, TABLE_NAME,
'--- an INTEGER PRIMARY KEY is the rowid without an index of its own and is listed as the clustered "PRIMARY KEY"
Private Sub pvBuildIndexes(ByVal hDb As LongPtr, aRestrictions() As Variant, uRows As UcsOsqSchemaRows)
    Const FUNC_NAME     As String = "pvBuildIndexes"
    Dim vTable          As Variant
    Dim sTable          As String
    Dim sSchema         As String
    Dim hStmt           As LongPtr
    Dim sName           As String
    Dim bClustered      As Boolean

    On Error GoTo EH
    pvDefineColumns uRows, Array("TABLE_CATALOG", DBTYPE_WSTR, "TABLE_SCHEMA", DBTYPE_WSTR, "TABLE_NAME", DBTYPE_WSTR, "INDEX_CATALOG", DBTYPE_WSTR, _
        "INDEX_SCHEMA", DBTYPE_WSTR, "INDEX_NAME", DBTYPE_WSTR, "PRIMARY_KEY", DBTYPE_BOOL, "UNIQUE", DBTYPE_BOOL, "CLUSTERED", DBTYPE_BOOL, _
        "TYPE", DBTYPE_UI2, "FILL_FACTOR", DBTYPE_I4, "INITIAL_SIZE", DBTYPE_I4, "NULLS", DBTYPE_I4, "SORT_BOOKMARKS", DBTYPE_BOOL, _
        "AUTO_UPDATE", DBTYPE_BOOL, "NULL_COLLATION", DBTYPE_I4, "ORDINAL_POSITION", DBTYPE_UI4, "COLUMN_NAME", DBTYPE_WSTR, "COLUMN_GUID", DBTYPE_GUID, _
        "COLUMN_PROPID", DBTYPE_UI4, "COLLATION", DBTYPE_I2, "CARDINALITY", DBTYPE_UI8, "PAGES", DBTYPE_I4, "FILTER_CONDITION", DBTYPE_WSTR, _
        "INTEGRATED", DBTYPE_BOOL)
    If Not pvMatches(aRestrictions(3), DBPROPVAL_IT_BTREE) Then
        Exit Sub
    End If
    For Each vTable In pvGetTableList(hDb)
        If vTable(2) <> "VIEW" And pvMatches(aRestrictions(0), Null) And pvMatches(aRestrictions(1), vTable(0)) And pvMatches(aRestrictions(4), vTable(1)) Then
            sSchema = QuoteString(CStr(vTable(0)))
            sTable = QuoteString(CStr(vTable(1)))
            hStmt = SqlitePrepare(hDb, "SELECT 'PRIMARY KEY', 1, 'pk', 1, 1, name, 0 FROM pragma_table_info(" & sTable & ", " & sSchema & ") " & _
                "WHERE pk > 0 AND NOT EXISTS (SELECT 1 FROM pragma_index_list(" & sTable & ", " & sSchema & ") WHERE origin = 'pk') " & _
                "UNION ALL SELECT il.name, il.""unique"", il.origin, il.origin = 'pk' AND NOT EXISTS (SELECT 1 FROM pragma_index_xinfo(il.name, " & sSchema & ") WHERE cid = -1), " & _
                "x.seqno + 1, x.name, x.""desc"" FROM pragma_index_list(" & sTable & ", " & sSchema & ") AS il JOIN pragma_index_xinfo(il.name, " & sSchema & ") AS x " & _
                "WHERE x.key = 1 ORDER BY 1, 5")
            Do While SqliteStep(hDb, hStmt)
                sName = SqliteColumnText(hStmt, 0)
                If pvMatches(aRestrictions(2), sName) Then
                    bClustered = (SqliteColumnValue(hStmt, 3) <> 0)
                    pvAddRow uRows, Array(Null, vTable(0), vTable(1), Null, vTable(0), sName, (SqliteColumnText(hStmt, 2) = "pk"), _
                        (SqliteColumnValue(hStmt, 1) <> 0), bClustered, DBPROPVAL_IT_BTREE, Null, Null, DBPROPVAL_IN_ALLOWNULL, False, True, _
                        DBPROPVAL_NC_LOW, SqliteColumnValue(hStmt, 4), SqliteColumnValue(hStmt, 5), Null, Null, _
                        IIf(SqliteColumnValue(hStmt, 6) <> 0, DB_COLLATION_DESC, DB_COLLATION_ASC), Null, Null, Null, bClustered)
                End If
            Loop
            SqliteFinalize hStmt
        End If
    Next
    Exit Sub
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Sub

'--- tables and views of all databases but temp as Array(schema, name, TABLE_TYPE)
Private Function pvGetTableList(ByVal hDb As LongPtr) As Collection
    Const FUNC_NAME     As String = "pvGetTableList"
    Dim cSchemas        As Collection
    Dim hStmt           As LongPtr
    Dim vSchema         As Variant
    Dim sName           As String
    Dim sType           As String

    On Error GoTo EH
    Set cSchemas = New Collection
    hStmt = SqlitePrepare(hDb, "SELECT name FROM pragma_database_list WHERE name <> 'temp' ORDER BY seq")
    Do While SqliteStep(hDb, hStmt)
        cSchemas.Add SqliteColumnText(hStmt, 0)
    Loop
    SqliteFinalize hStmt
    Set pvGetTableList = New Collection
    For Each vSchema In cSchemas
        hStmt = SqlitePrepare(hDb, "SELECT name, type FROM " & QuoteIdentifier(CStr(vSchema)) & ".sqlite_master WHERE type IN ('table', 'view') ORDER BY name")
        Do While SqliteStep(hDb, hStmt)
            sName = SqliteColumnText(hStmt, 0)
            If SqliteColumnText(hStmt, 1) = "view" Then
                sType = "VIEW"
            ElseIf LCase$(Left$(sName, 7)) = "sqlite_" Then
                sType = "SYSTEM TABLE"
            Else
                sType = "TABLE"
            End If
            pvGetTableList.Add Array(CStr(vSchema), sName, sType)
        Loop
        SqliteFinalize hStmt
    Next
    Exit Function
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Function

'--- the catalog is always NULL, the schema is the SQLite database name (main, attached ones)
Private Function pvMatchesTable(aRestrictions() As Variant, vTable As Variant) As Boolean
    pvMatchesTable = pvMatches(aRestrictions(0), Null) And pvMatches(aRestrictions(1), vTable(0)) And pvMatches(aRestrictions(2), vTable(1))
End Function

'--- VT_EMPTY and NULL restrictions pass everything, others compare as text without case
Private Function pvMatches(vRestriction As Variant, ByVal vValue As Variant) As Boolean
    If IsEmpty(vRestriction) Or IsNull(vRestriction) Then
        pvMatches = True
    ElseIf Not IsNull(vValue) Then
        pvMatches = (StrComp(CStr(vRestriction), CStr(vValue), vbTextCompare) = 0)
    End If
End Function

'--- CHARACTER_MAXIMUM_LENGTH, CHARACTER_OCTET_LENGTH, NUMERIC_PRECISION, NUMERIC_SCALE, DATETIME_PRECISION
Private Function pvGetTypeDetails(uCol As UcsOsqColumn) As Variant
    Select Case uCol.DbType
    Case DBTYPE_WSTR
        pvGetTypeDetails = Array(CLng(uCol.Size), CLng(uCol.Size) * 2, Null, Null, Null)
    Case DBTYPE_BYTES
        pvGetTypeDetails = Array(CLng(uCol.Size), CLng(uCol.Size), Null, Null, Null)
    Case DBTYPE_DATE, DBTYPE_DBDATE, DBTYPE_DBTIME
        pvGetTypeDetails = Array(Null, Null, Null, Null, 0&)
    Case DBTYPE_BOOL, DBTYPE_GUID
        pvGetTypeDetails = Array(Null, Null, Null, Null, Null)
    Case Else
        pvGetTypeDetails = Array(Null, Null, CLng(uCol.Precision), Null, Null)
    End Select
End Function

'--- columns of a schema rowset from pairs of name and DBTYPE
Private Sub pvDefineColumns(uRows As UcsOsqSchemaRows, vColumns As Variant)
    Dim lIdx            As Long

    uRows.ColumnCount = (UBound(vColumns) + 1) \ 2
    ReDim uRows.Columns(0 To uRows.ColumnCount - 1) As UcsOsqColumn
    For lIdx = 0 To uRows.ColumnCount - 1
        InitMetaColumn uRows.Columns(lIdx), CStr(vColumns(2 * lIdx)), vColumns(2 * lIdx + 1)
    Next
    ReDim uRows.Values(0 To uRows.ColumnCount - 1, 0 To 15) As Variant
    uRows.RowCount = 0
End Sub

'--- appends a row from values in column order, missing trailing values are NULL
Private Sub pvAddRow(uRows As UcsOsqSchemaRows, vValues As Variant)
    Dim lIdx            As Long

    If uRows.RowCount > UBound(uRows.Values, 2) Then
        ReDim Preserve uRows.Values(0 To uRows.ColumnCount - 1, 0 To 2 * uRows.RowCount - 1) As Variant
    End If
    For lIdx = 0 To uRows.ColumnCount - 1
        If lIdx <= UBound(vValues) Then
            uRows.Values(lIdx, uRows.RowCount) = vValues(lIdx)
        Else
            uRows.Values(lIdx, uRows.RowCount) = Null
        End If
    Next
    uRows.RowCount = uRows.RowCount + 1
End Sub
