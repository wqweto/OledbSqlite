Attribute VB_Name = "mdOsqSchema"
'=========================================================================
'
' OledbSqlite
' Schema rowsets of IDBSchemaRowset (TABLES, COLUMNS, PRIMARY_KEYS, INDEXES,
' FOREIGN_KEYS, VIEWS) built from the SQLite catalog as static rowsets
'
' The catalog is NULL and the schema is SQLite's database name (main and
' attached ones, not temp). Every restriction is supported and compared
' as case-insensitive text. COLUMNS types follow the rowset rules
' (InitColumnType), nullability and defaults come from pragma_table_info.
' INDEXES come from pragma_index_list and pragma_index_xinfo, key columns
' only. An INTEGER PRIMARY KEY is the rowid itself and shows as index
' "PRIMARY KEY", CLUSTERED. FOREIGN_KEYS come from pragma_foreign_key_list,
' SQLite keeps no constraint names, so FK_NAME is FK_<table>_<parent> (with
' _2, _3 for more keys to the same parent in declaration order) and PK_NAME
' is the parent's unique index on the referenced columns. VIEWS give the
' CREATE VIEW statement as stored. Unsupported schemas return E_INVALIDARG.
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
    vSchemas = Array(STR_DBSCHEMA_TABLES, STR_DBSCHEMA_COLUMNS, STR_DBSCHEMA_PRIMARY_KEYS, STR_DBSCHEMA_INDEXES, STR_DBSCHEMA_FOREIGN_KEYS, STR_DBSCHEMA_VIEWS)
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
    ElseIf IsEqualGuid(uSchema, GuidFromString(STR_DBSCHEMA_FOREIGN_KEYS)) Then
        pvBuildForeignKeys oSession.frDbHandle, aRestrictions, uRows
    ElseIf IsEqualGuid(uSchema, GuidFromString(STR_DBSCHEMA_VIEWS)) Then
        pvBuildViews oSession.frDbHandle, aRestrictions, uRows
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
    ElseIf IsEqualGuid(uSchema, GuidFromString(STR_DBSCHEMA_FOREIGN_KEYS)) Then
        pvGetRestrictionCount = 6
    ElseIf IsEqualGuid(uSchema, GuidFromString(STR_DBSCHEMA_VIEWS)) Then
        pvGetRestrictionCount = 3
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

'--- restrictions: PK_TABLE_CATALOG, PK_TABLE_SCHEMA, PK_TABLE_NAME, FK_TABLE_CATALOG, FK_TABLE_SCHEMA, FK_TABLE_NAME,
'--- the parent of a foreign key is always in the schema of its table
Private Sub pvBuildForeignKeys(ByVal hDb As LongPtr, aRestrictions() As Variant, uRows As UcsOsqSchemaRows)
    Const FUNC_NAME     As String = "pvBuildForeignKeys"
    Dim vTable          As Variant
    Dim sSchema         As String
    Dim lFirstRow       As Long
    Dim hStmt           As LongPtr
    Dim lLastId         As Long
    Dim sKeyNames       As String
    Dim sParent         As String
    Dim sKeyName        As String
    Dim lIdx            As Long

    On Error GoTo EH
    pvDefineColumns uRows, Array("PK_TABLE_CATALOG", DBTYPE_WSTR, "PK_TABLE_SCHEMA", DBTYPE_WSTR, "PK_TABLE_NAME", DBTYPE_WSTR, "PK_COLUMN_NAME", DBTYPE_WSTR, _
        "PK_COLUMN_GUID", DBTYPE_GUID, "PK_COLUMN_PROPID", DBTYPE_UI4, "FK_TABLE_CATALOG", DBTYPE_WSTR, "FK_TABLE_SCHEMA", DBTYPE_WSTR, "FK_TABLE_NAME", DBTYPE_WSTR, _
        "FK_COLUMN_NAME", DBTYPE_WSTR, "FK_COLUMN_GUID", DBTYPE_GUID, "FK_COLUMN_PROPID", DBTYPE_UI4, "ORDINAL", DBTYPE_UI4, "UPDATE_RULE", DBTYPE_WSTR, _
        "DELETE_RULE", DBTYPE_WSTR, "PK_NAME", DBTYPE_WSTR, "FK_NAME", DBTYPE_WSTR, "DEFERRABILITY", DBTYPE_I2)
    For Each vTable In pvGetTableList(hDb)
        If vTable(2) <> "VIEW" And pvMatches(aRestrictions(0), Null) And pvMatches(aRestrictions(1), vTable(0)) And pvMatches(aRestrictions(3), Null) _
                And pvMatches(aRestrictions(4), vTable(0)) And pvMatches(aRestrictions(5), vTable(1)) Then
            sSchema = QuoteString(CStr(vTable(0)))
            lFirstRow = uRows.RowCount
            '--- ids count from the last declared key, PK_COLUMN_NAME of a key without parent columns is the parent's primary key
            hStmt = SqlitePrepare(hDb, "SELECT fk.id, COALESCE(m.name, fk.""table""), fk.""from"", COALESCE(fk.""to"", p.name), fk.seq + 1, fk.on_update, fk.on_delete " & _
                "FROM pragma_foreign_key_list(" & QuoteString(CStr(vTable(1))) & ", " & sSchema & ") AS fk " & _
                "LEFT JOIN " & QuoteIdentifier(CStr(vTable(0))) & ".sqlite_master AS m ON m.type = 'table' AND m.name = fk.""table"" COLLATE NOCASE " & _
                "LEFT JOIN pragma_table_info(fk.""table"", " & sSchema & ") AS p ON fk.""to"" IS NULL AND p.pk = fk.seq + 1 ORDER BY fk.id DESC, fk.seq")
            lLastId = -1
            sKeyNames = vbNullChar
            Do While SqliteStep(hDb, hStmt)
                sParent = SqliteColumnText(hStmt, 1)
                If SqliteColumnValue(hStmt, 0) <> lLastId Then
                    lLastId = SqliteColumnValue(hStmt, 0)
                    sKeyName = "FK_" & vTable(1) & "_" & sParent
                    lIdx = 1
                    Do While InStr(sKeyNames, vbNullChar & LCase$(sKeyName) & vbNullChar) > 0
                        lIdx = lIdx + 1
                        sKeyName = "FK_" & vTable(1) & "_" & sParent & "_" & lIdx
                    Loop
                    sKeyNames = sKeyNames & LCase$(sKeyName) & vbNullChar
                End If
                If pvMatches(aRestrictions(2), sParent) Then
                    pvAddRow uRows, Array(Null, vTable(0), sParent, SqliteColumnValue(hStmt, 3), Null, Null, Null, vTable(0), vTable(1), SqliteColumnText(hStmt, 2), _
                        Null, Null, SqliteColumnValue(hStmt, 4), pvGetRuleName(SqliteColumnText(hStmt, 5)), pvGetRuleName(SqliteColumnText(hStmt, 6)), Null, sKeyName)
                End If
            Loop
            SqliteFinalize hStmt
            pvFillKeyNames hDb, uRows, lFirstRow
        End If
    Next
    Exit Sub
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Sub

'--- restrictions: TABLE_CATALOG, TABLE_SCHEMA, TABLE_NAME, a view with triggers (INSTEAD OF) is updatable through SQL
Private Sub pvBuildViews(ByVal hDb As LongPtr, aRestrictions() As Variant, uRows As UcsOsqSchemaRows)
    Const FUNC_NAME     As String = "pvBuildViews"
    Dim vSchema         As Variant
    Dim sSchema         As String
    Dim hStmt           As LongPtr
    Dim sName           As String

    On Error GoTo EH
    pvDefineColumns uRows, Array("TABLE_CATALOG", DBTYPE_WSTR, "TABLE_SCHEMA", DBTYPE_WSTR, "TABLE_NAME", DBTYPE_WSTR, "VIEW_DEFINITION", DBTYPE_WSTR, _
        "CHECK_OPTION", DBTYPE_BOOL, "IS_UPDATABLE", DBTYPE_BOOL, "DESCRIPTION", DBTYPE_WSTR, "DATE_CREATED", DBTYPE_DATE, "DATE_MODIFIED", DBTYPE_DATE)
    For Each vSchema In pvGetSchemaList(hDb)
        If pvMatches(aRestrictions(0), Null) And pvMatches(aRestrictions(1), vSchema) Then
            sSchema = QuoteIdentifier(CStr(vSchema))
            hStmt = SqlitePrepare(hDb, "SELECT v.name, v.sql, EXISTS (SELECT 1 FROM " & sSchema & ".sqlite_master AS t WHERE t.type = 'trigger' AND t.tbl_name = v.name) " & _
                "FROM " & sSchema & ".sqlite_master AS v WHERE v.type = 'view' ORDER BY v.name")
            Do While SqliteStep(hDb, hStmt)
                sName = SqliteColumnText(hStmt, 0)
                If pvMatches(aRestrictions(2), sName) Then
                    pvAddRow uRows, Array(Null, vSchema, sName, SqliteColumnValue(hStmt, 1), False, (SqliteColumnValue(hStmt, 2) <> 0))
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

'--- PK_NAME of the foreign key rows from lFirstRow on, rows of one key (same FK_NAME) are adjacent
Private Sub pvFillKeyNames(ByVal hDb As LongPtr, uRows As UcsOsqSchemaRows, ByVal lFirstRow As Long)
    Const IDX_PK_SCHEMA As Long = 1
    Const IDX_PK_TABLE  As Long = 2
    Const IDX_PK_COLUMN As Long = 3
    Const IDX_PK_NAME   As Long = 15
    Const IDX_FK_NAME   As Long = 16
    Dim lRow            As Long
    Dim lLastRow        As Long
    Dim sColumns        As String
    Dim vKeyName        As Variant
    Dim lIdx            As Long

    lRow = lFirstRow
    Do While lRow < uRows.RowCount
        lLastRow = lRow
        sColumns = vbNullChar & LCase$(uRows.Values(IDX_PK_COLUMN, lRow) & vbNullString) & vbNullChar
        Do While lLastRow + 1 < uRows.RowCount
            If uRows.Values(IDX_FK_NAME, lLastRow + 1) <> uRows.Values(IDX_FK_NAME, lRow) Then
                Exit Do
            End If
            lLastRow = lLastRow + 1
            sColumns = sColumns & LCase$(uRows.Values(IDX_PK_COLUMN, lLastRow) & vbNullString) & vbNullChar
        Loop
        vKeyName = pvGetKeyName(hDb, CStr(uRows.Values(IDX_PK_SCHEMA, lRow)), CStr(uRows.Values(IDX_PK_TABLE, lRow)), sColumns, lLastRow - lRow + 1)
        For lIdx = lRow To lLastRow
            uRows.Values(IDX_PK_NAME, lIdx) = vKeyName
        Next
        lRow = lLastRow + 1
    Loop
End Sub

'--- the parent's unique index on exactly these columns (sColumns delimited by vbNullChar, lower case, any order),
'--- "PRIMARY KEY" for the rowid as in INDEXES, NULL when the parent has no such key
Private Function pvGetKeyName(ByVal hDb As LongPtr, sSchema As String, sTable As String, sColumns As String, ByVal lColumnCount As Long) As Variant
    Const FUNC_NAME     As String = "pvGetKeyName"
    Dim hStmt           As LongPtr
    Dim sName           As String
    Dim sKey            As String
    Dim bMatch          As Boolean
    Dim lCount          As Long

    On Error GoTo EH
    pvGetKeyName = Null
    hStmt = SqlitePrepare(hDb, "SELECT 0, il.name, x.name FROM pragma_index_list(" & QuoteString(sTable) & ", " & QuoteString(sSchema) & ") AS il " & _
        "JOIN pragma_index_xinfo(il.name, " & QuoteString(sSchema) & ") AS x WHERE il.""unique"" AND x.key = 1 " & _
        "UNION ALL SELECT 1, 'PRIMARY KEY', name FROM pragma_table_info(" & QuoteString(sTable) & ", " & QuoteString(sSchema) & ") WHERE pk > 0 ORDER BY 1, 2")
    Do While SqliteStep(hDb, hStmt)
        sName = SqliteColumnText(hStmt, 1)
        If sName <> sKey Then
            If bMatch And lCount = lColumnCount Then
                Exit Do
            End If
            sKey = sName
            bMatch = True
            lCount = 0
        End If
        lCount = lCount + 1
        If InStr(sColumns, vbNullChar & LCase$(SqliteColumnText(hStmt, 2)) & vbNullChar) = 0 Then
            bMatch = False
        End If
    Loop
    SqliteFinalize hStmt
    If bMatch And lCount = lColumnCount Then
        pvGetKeyName = sKey
    End If
    Exit Function
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Function

'--- the rules of OLE DB, RESTRICT is NO ACTION checked at once
Private Function pvGetRuleName(sAction As String) As String
    Select Case UCase$(sAction)
    Case "CASCADE", "SET NULL", "SET DEFAULT"
        pvGetRuleName = UCase$(sAction)
    Case Else
        pvGetRuleName = "NO ACTION"
    End Select
End Function

'--- names of all databases but temp
Private Function pvGetSchemaList(ByVal hDb As LongPtr) As Collection
    Const FUNC_NAME     As String = "pvGetSchemaList"
    Dim hStmt           As LongPtr

    On Error GoTo EH
    Set pvGetSchemaList = New Collection
    hStmt = SqlitePrepare(hDb, "SELECT name FROM pragma_database_list WHERE name <> 'temp' ORDER BY seq")
    Do While SqliteStep(hDb, hStmt)
        pvGetSchemaList.Add SqliteColumnText(hStmt, 0)
    Loop
    SqliteFinalize hStmt
    Exit Function
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Function

'--- tables and views of all databases but temp as Array(schema, name, TABLE_TYPE)
Private Function pvGetTableList(ByVal hDb As LongPtr) As Collection
    Const FUNC_NAME     As String = "pvGetTableList"
    Dim vSchema         As Variant
    Dim hStmt           As LongPtr
    Dim sName           As String
    Dim sType           As String

    On Error GoTo EH
    Set pvGetTableList = New Collection
    For Each vSchema In pvGetSchemaList(hDb)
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
