Attribute VB_Name = "mdOsqSqlite"
'=========================================================================
'
' OledbSqlite
' Thin helpers over the stub_sqlite3_* declares
'
' SqliteOpen initializes SQLite (the release build omits autoinit), opens
' the file as UTF-8 (URI names allowed) and registers the SQL functions
' osq_sortkey(text) (a CompareString sort key, so ORDER BY and comparisons
' match ADO's client cursor), osq_guid(x) and osq_guid_str(x). With a
' Password it opens through the osq-cipher VFS of mdOsqCipher, checks the
' key and gives an empty file the page size and reserve of the format.
' SqliteRegisterRegexp adds the regexp(pattern, text) that the REGEXP
' operator calls: SQLite's ext/misc/regexp.c of the static build
' (winsqlite3.dll has none) or VBScript.RegExp, where a leading (?i)
' ignores case. A handle
' shared through hDB keeps its reference count in the client data of
' the connection (SQLite 3.44+), not in VB globals which are per thread:
' SqliteAddRef counts one more data source, SqliteClose closes a handle
' SqliteOpen made on the last release and never closes another library's
' handle, which has the SQL functions only while data sources share it.
' The same client data has the handle's flags: owned by SqliteOpen and,
' through SqliteSetHandleFlags, RC6 Compat, so data sources sharing the
' handle read values as RC6 does too.
' Prepare,
' step and exec raise VB errors with SQLite's message and an HRESULT from
' SqliteGetHResult (CONSTRAINT, BUSY/LOCKED, NOMEM, PERM/READONLY, else
' DB_E_ERRORSINCOMMAND). Column readers return Variants, integers past the
' Long range as Decimal, SqliteBindVariant binds them back.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "mdOsqSqlite"

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsOsqRegexpEngine
    ucsRgxAuto
    ucsRgxBuiltin
    ucsRgxVBScript
End Enum

Public Enum UcsOsqHandleFlags
    ucsHflOwned = 1
    ucsHflRc6Compat = 2
End Enum

'=========================================================================
' Constants and member variables
'=========================================================================

Public Const STR_SORTKEY_FUNCTION       As String = "osq_sortkey"
Public Const STR_GUID_FUNCTION          As String = "osq_guid"
Public Const STR_GUID_STR_FUNCTION      As String = "osq_guid_str"
Private Const STR_REFS_CLIENTDATA       As String = "osq_refs"
Private Const LNG_CLIENTDATA_VERSION    As Long = 3044000
Private Const OFS_REFS_COUNT            As Long = 0
Private Const OFS_REFS_FLAGS            As Long = 4
Private Const LNG_REFS_SIZE             As Long = 8
Private Const STR_OWNED_TABLE           As String = "temp.osq_owned"
Private Const STR_REGEXP_FUNCTION       As String = "regexp"
Private Const STR_REGEXP_IGNORECASE     As String = "(?i)"
Private Const ERR_REGEXP_FIRST          As Long = 5017
Private Const ERR_REGEXP_LAST           As Long = 5021

Private m_baSortKey()               As Byte
Private m_lSortKeySize              As Long
Private m_lVersionNumber            As Long
Private m_lFreeMemPtr               As LongPtr
Private m_cyDeadline                As Currency
Private m_bTimedOut                 As Boolean
Private m_sRegexpPattern            As String
Private m_oRegexp                   As Object

'=========================================================================
' Error management
'=========================================================================

Private Sub RaiseError(sFunction As String)
    PopRaiseError PushError, STR_MODULE_NAME, sFunction
End Sub

'=========================================================================
' Functions
'=========================================================================

'--- a Password opens the file through the osq-cipher VFS of mdOsqCipher in the SQLCipher format of Encryption
Public Function SqliteOpen(sFile As String, ByVal bReadOnly As Boolean, Optional ByVal NoCreate As Boolean, _
            Optional Password As String, Optional ByVal Encryption As UcsOsqCipherFormat) As LongPtr
    Const FUNC_NAME     As String = "SqliteOpen"
    Dim baFile()        As Byte
    Dim lFlags          As Long
    Dim baVfs()         As Byte
    Dim lVfsPtr         As LongPtr
    Dim hDb             As LongPtr
    Dim lResult         As Long
    Dim sError          As String
    Dim vErr            As Variant

    On Error GoTo EH
    baFile = ToUtf8Array(sFile)
    If bReadOnly Then
        lFlags = SQLITE_OPEN_READONLY
    ElseIf NoCreate Then
        lFlags = SQLITE_OPEN_READWRITE
    Else
        lFlags = SQLITE_OPEN_READWRITE Or SQLITE_OPEN_CREATE
    End If
    '--- SQLite initializes itself on open, explicit so a failure has its own error, a no-op once initialized
    lResult = stub_sqlite3_initialize()
    If lResult <> SQLITE_OK Then
        On Error GoTo 0
        Err.Raise E_FAIL, , "Cannot initialize SQLite: " & lResult
    End If
    If LenB(Password) <> 0 Then
        baVfs = ToUtf8Array(CipherBeginOpen(Password, Encryption))
        lVfsPtr = VarPtr(baVfs(0))
    End If
    lResult = stub_sqlite3_open_v2(VarPtr(baFile(0)), VarPtr(hDb), lFlags Or SQLITE_OPEN_URI, lVfsPtr)
    '--- the key context goes to the main file, unless the open failed before it
    CipherEndOpen
    If lResult <> SQLITE_OK Then
        sError = SqliteGetError(hDb, lResult)
        If hDb <> 0 Then
            Call stub_sqlite3_close_v2(hDb)
        End If
        On Error GoTo 0
        Err.Raise E_FAIL, , "Cannot open " & sFile & ": " & sError
    End If
    lResult = SqliteRegisterFunctions(hDb)
    If lResult <> SQLITE_OK Then
        sError = SqliteGetError(hDb, lResult)
        Call stub_sqlite3_close_v2(hDb)
        On Error GoTo 0
        Err.Raise E_FAIL, , "Cannot register the SQL functions: " & sError
    End If
    If pvHasClientData() Then
        lResult = pvSetRefs(hDb, pvAllocRefs(Owned:=True))
        If lResult <> SQLITE_OK Then
            Call stub_sqlite3_close_v2(hDb)
            On Error GoTo 0
            Err.Raise E_FAIL, , "Cannot set the client data: " & lResult
        End If
    End If
    If lVfsPtr <> NULL_PTR Then
        pvPrepareCipher hDb, sFile, bReadOnly, Encryption
    End If
    SqliteOpen = hDb
    Exit Function
EH:
    vErr = PushError
    CipherEndOpen
    If hDb <> 0 Then
        Call stub_sqlite3_close_v2(hDb)
    End If
    PopRaiseError vErr, STR_MODULE_NAME, FUNC_NAME
End Function

'--- one more data source on hDb (any thread), a handle of another library counts its owner as the first reference
Public Sub SqliteAddRef(ByVal hDb As LongPtr)
    Const FUNC_NAME     As String = "SqliteAddRef"
    Dim lNewPtr         As LongPtr
    Dim lRefsPtr        As LongPtr
    Dim lResult         As Long
    Dim lRefs           As Long
    Dim bOwned          As Boolean

    On Error GoTo EH
    If hDb = 0 Then
        On Error GoTo 0
        Err.Raise E_INVALIDARG, , "hDB is 0"
    End If
    If Not pvHasClientData() Then
        On Error GoTo 0
        Err.Raise E_FAIL, , "hDB needs SQLite 3.44 or later, this is " & SqliteGetVersion()
    End If
    lNewPtr = pvAllocRefs(Owned:=False)
    Call stub_sqlite3_mutex_enter(stub_sqlite3_db_mutex(hDb))
    lRefsPtr = pvGetRefs(hDb)
    If lRefsPtr = 0 Then
        lResult = pvSetRefs(hDb, lNewPtr)
        If lResult = SQLITE_OK Then
            lRefsPtr = lNewPtr
        End If
        lNewPtr = 0
    End If
    If lRefsPtr <> 0 Then
        lRefs = PeekLong(lRefsPtr + OFS_REFS_COUNT) + 1
        Call PokeLong(lRefsPtr + OFS_REFS_COUNT, lRefs)
        bOwned = (PeekLong(lRefsPtr + OFS_REFS_FLAGS) And ucsHflOwned) <> 0
    End If
    Call stub_sqlite3_mutex_leave(stub_sqlite3_db_mutex(hDb))
    FreeMem lNewPtr
    If lRefsPtr = 0 Then
        On Error GoTo 0
        Err.Raise E_FAIL, , "Cannot set the client data of hDB: " & lResult
    End If
    If Not bOwned And lRefs = 2 Then
        lResult = SqliteRegisterFunctions(hDb)
        If lResult <> SQLITE_OK Then
            SqliteClose hDb
            On Error GoTo 0
            Err.Raise E_FAIL, , "Cannot register the SQL functions on hDB: " & lResult
        End If
    End If
    Exit Sub
EH:
    RaiseError FUNC_NAME
End Sub

'--- called from Class_Terminate of the data source so no error handler
Public Sub SqliteClose(ByVal hDb As LongPtr)
    Dim lRefsPtr        As LongPtr
    Dim lRefs           As Long
    Dim bOwned          As Boolean

    If hDb = 0 Then
        Exit Sub
    End If
    If pvHasClientData() Then
        Call stub_sqlite3_mutex_enter(stub_sqlite3_db_mutex(hDb))
        lRefsPtr = pvGetRefs(hDb)
        If lRefsPtr <> 0 Then
            lRefs = PeekLong(lRefsPtr + OFS_REFS_COUNT) - 1
            Call PokeLong(lRefsPtr + OFS_REFS_COUNT, lRefs)
            bOwned = (PeekLong(lRefsPtr + OFS_REFS_FLAGS) And ucsHflOwned) <> 0
        End If
        Call stub_sqlite3_mutex_leave(stub_sqlite3_db_mutex(hDb))
        If lRefsPtr <> 0 Then
            If Not bOwned And lRefs = 1 Then
                pvUnregisterFunctions hDb
            End If
            If lRefs > 0 Or Not bOwned Then
                Exit Sub
            End If
        End If
    End If
    Call stub_sqlite3_close_v2(hDb)
End Sub

'--- views compare and sort text by the sort key of ADO's client cursor, GUID columns hold 16-byte blobs
Public Function SqliteRegisterFunctions(ByVal hDb As LongPtr) As Long
    Dim vFunctions      As Variant
    Dim lIdx            As Long
    Dim baName()        As Byte

    vFunctions = Array(STR_SORTKEY_FUNCTION, pvAddr(AddressOf pvSortKeyFunc), STR_GUID_FUNCTION, pvAddr(AddressOf pvGuidFunc), _
        STR_GUID_STR_FUNCTION, pvAddr(AddressOf pvGuidStrFunc))
    For lIdx = 0 To UBound(vFunctions) Step 2
        baName = ToUtf8Array(CStr(vFunctions(lIdx)))
        SqliteRegisterFunctions = stub_sqlite3_create_function_v2(hDb, VarPtr(baName(0)), 1, SQLITE_UTF16LE Or SQLITE_DETERMINISTIC, 0, vFunctions(lIdx + 1), 0, 0, 0)
        If SqliteRegisterFunctions <> SQLITE_OK Then
            Exit Function
        End If
    Next
End Function

'--- regexp(pattern, text) for the REGEXP operator: ext/misc/regexp.c when the SQLite in use has it (unless
'--- VBScript), else VBScript.RegExp (unless Builtin, which leaves the operator without a function)
Public Function SqliteRegisterRegexp(ByVal hDb As LongPtr, ByVal eEngine As UcsOsqRegexpEngine) As Long
    Dim baName()        As Byte

    If eEngine <> ucsRgxVBScript And pvHasRegexp() Then
        SqliteRegisterRegexp = stub_sqlite3_regexp_init(hDb, NULL_PTR, NULL_PTR)
    ElseIf eEngine <> ucsRgxBuiltin Then
        baName = ToUtf8Array(STR_REGEXP_FUNCTION)
        SqliteRegisterRegexp = stub_sqlite3_create_function_v2(hDb, VarPtr(baName(0)), 2, SQLITE_UTF16LE Or SQLITE_DETERMINISTIC, 0, pvAddr(AddressOf pvRegexpFunc), 0, 0, 0)
    End If
End Function

Public Function SqliteGetFileName(ByVal hDb As LongPtr) As String
    Dim baMain()        As Byte

    baMain = ToUtf8Array("main")
    SqliteGetFileName = Utf8ToString(stub_sqlite3_db_filename(hDb, VarPtr(baMain(0))))
End Function

'--- sets or clears eFlags in the client data of hDb, no-op before SQLite 3.44
Public Sub SqliteSetHandleFlags(ByVal hDb As LongPtr, ByVal eFlags As UcsOsqHandleFlags, ByVal bValue As Boolean)
    Dim lRefsPtr        As LongPtr

    If Not pvHasClientData() Then
        Exit Sub
    End If
    Call stub_sqlite3_mutex_enter(stub_sqlite3_db_mutex(hDb))
    lRefsPtr = pvGetRefs(hDb)
    If lRefsPtr <> 0 Then
        If bValue Then
            Call PokeLong(lRefsPtr + OFS_REFS_FLAGS, PeekLong(lRefsPtr + OFS_REFS_FLAGS) Or eFlags)
        Else
            Call PokeLong(lRefsPtr + OFS_REFS_FLAGS, PeekLong(lRefsPtr + OFS_REFS_FLAGS) And Not eFlags)
        End If
    End If
    Call stub_sqlite3_mutex_leave(stub_sqlite3_db_mutex(hDb))
End Sub

'--- whether all of eFlags are set in the client data of hDb, False before SQLite 3.44
Public Function SqliteGetHandleFlags(ByVal hDb As LongPtr, ByVal eFlags As UcsOsqHandleFlags) As Boolean
    Dim lRefsPtr        As LongPtr

    If Not pvHasClientData() Then
        Exit Function
    End If
    Call stub_sqlite3_mutex_enter(stub_sqlite3_db_mutex(hDb))
    lRefsPtr = pvGetRefs(hDb)
    If lRefsPtr <> 0 Then
        SqliteGetHandleFlags = (PeekLong(lRefsPtr + OFS_REFS_FLAGS) And eFlags) = eFlags
    End If
    Call stub_sqlite3_mutex_leave(stub_sqlite3_db_mutex(hDb))
End Function

Public Function SqliteIsReadOnly(ByVal hDb As LongPtr) As Boolean
    Dim baMain()        As Byte

    baMain = ToUtf8Array("main")
    SqliteIsReadOnly = (stub_sqlite3_db_readonly(hDb, VarPtr(baMain(0))) = 1)
End Function

Public Function SqliteGetError(ByVal hDb As LongPtr, Optional ByVal ErrCode As Long) As String
    If hDb <> 0 Then
        SqliteGetError = ToString(stub_sqlite3_errmsg16(hDb))
    Else
        SqliteGetError = "SQLite error " & ErrCode
    End If
End Function

Public Function SqlitePrepare(ByVal hDb As LongPtr, sSql As String, Optional TailPos As Long) As LongPtr
    Dim hStmt           As LongPtr
    Dim lTailPtr        As LongPtr
    Dim lResult         As Long

    lResult = stub_sqlite3_prepare16_v2(hDb, StrPtr(sSql) + TailPos * 2, LenB(sSql) - TailPos * 2, VarPtr(hStmt), VarPtr(lTailPtr))
    If lResult <> SQLITE_OK Then
        If hStmt <> 0 Then
            Call stub_sqlite3_finalize(hStmt)
        End If
        On Error GoTo 0
        Err.Raise DB_E_ERRORSINCOMMAND, , SqliteGetError(hDb, lResult)
    End If
    If lTailPtr <> 0 Then
        TailPos = (lTailPtr - StrPtr(sSql)) \ 2
    Else
        TailPos = Len(sSql)
    End If
    SqlitePrepare = hStmt
End Function

'--- returns 0 instead of raising when the statement does not compile (probing for rowid, views, etc.)
Public Function SqliteTryPrepare(ByVal hDb As LongPtr, sSql As String) As LongPtr
    Dim hStmt           As LongPtr

    If stub_sqlite3_prepare16_v2(hDb, StrPtr(sSql), LenB(sSql), VarPtr(hStmt), 0) <> SQLITE_OK Then
        SqliteFinalize hStmt
    End If
    SqliteTryPrepare = hStmt
End Function

Public Sub SqliteFinalize(hStmt As LongPtr)
    If hStmt <> 0 Then
        Call stub_sqlite3_finalize(hStmt)
        hStmt = 0
    End If
End Sub

Public Function SqliteStep(ByVal hDb As LongPtr, ByVal hStmt As LongPtr) As Boolean
    Const SQLITE_INTERRUPT                      As Long = 9
    Dim lResult         As Long

    lResult = stub_sqlite3_step(hStmt)
    Select Case lResult
    Case SQLITE_ROW
        SqliteStep = True
    Case SQLITE_DONE
        SqliteStep = False
    Case Else
        lResult = stub_sqlite3_reset(hStmt)
        On Error GoTo 0
        If m_bTimedOut And (lResult And &HFF&) = SQLITE_INTERRUPT Then
            Err.Raise DB_E_ABORTLIMITREACHED, , "Query timeout expired"
        End If
        Err.Raise SqliteGetHResult(lResult), , SqliteGetError(hDb, lResult)
    End Select
End Function

'--- statements of hDb stepped from now on fail after lSeconds with DB_E_ABORTLIMITREACHED, 0 for no limit
Public Sub SqliteSetTimeout(ByVal hDb As LongPtr, ByVal lSeconds As Long)
    Const LNG_PROGRESS_OPS                      As Long = 1000
    Dim cyFrequency     As Currency

    m_bTimedOut = False
    If lSeconds > 0 Then
        Call QueryPerformanceFrequency(cyFrequency)
        Call QueryPerformanceCounter(m_cyDeadline)
        m_cyDeadline = m_cyDeadline + cyFrequency * lSeconds
        Call stub_sqlite3_progress_handler(hDb, LNG_PROGRESS_OPS, pvAddr(AddressOf pvProgressHandler), 0)
    Else
        Call stub_sqlite3_progress_handler(hDb, 0, 0, 0)
    End If
End Sub

Public Function SqliteGetHResult(ByVal lResult As Long) As Long
    Select Case lResult And &HFF&
    Case SQLITE_CONSTRAINT
        SqliteGetHResult = DB_E_INTEGRITYVIOLATION
    Case SQLITE_BUSY, SQLITE_LOCKED
        SqliteGetHResult = DB_E_OBJECTOPEN
    Case SQLITE_NOMEM
        SqliteGetHResult = E_OUTOFMEMORY
    Case SQLITE_PERM, SQLITE_READONLY
        SqliteGetHResult = DB_SEC_E_PERMISSIONDENIED
    Case Else
        SqliteGetHResult = DB_E_ERRORSINCOMMAND
    End Select
End Function

Public Function SqliteExec(ByVal hDb As LongPtr, sSql As String) As Double
    Const FUNC_NAME     As String = "SqliteExec"
    Dim lPos            As Long
    Dim hStmt           As LongPtr

    On Error GoTo EH
    Do While lPos < Len(sSql)
        hStmt = SqlitePrepare(hDb, sSql, lPos)
        If hStmt = 0 Then
            Exit Do
        End If
        Do While SqliteStep(hDb, hStmt)
        Loop
        SqliteFinalize hStmt
    Loop
    SqliteExec = SqliteGetChanges(hDb)
    Exit Function
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Function

Public Function SqliteExecQuiet(ByVal hDb As LongPtr, sSql As String) As Long
    Dim baSql()         As Byte

    If hDb = 0 Then
        SqliteExecQuiet = SQLITE_ERROR
        Exit Function
    End If
    baSql = ToUtf8Array(sSql)
    SqliteExecQuiet = stub_sqlite3_exec(hDb, VarPtr(baSql(0)), 0, 0, 0)
End Function

'--- sTableSql belongs to the rowsets that add themselves, of any data source on hDb as the registry is a table in its temp schema,
'--- sDropSql runs when the last one goes away
Public Sub SqliteAddTableOwner(ByVal hDb As LongPtr, sTableSql As String, sDropSql As String)
    SqliteExec hDb, "CREATE TABLE IF NOT EXISTS " & STR_OWNED_TABLE & " (table_sql TEXT PRIMARY KEY, drop_sql TEXT, owners INTEGER);" & _
        "INSERT INTO " & STR_OWNED_TABLE & " VALUES (" & QuoteString(sTableSql) & ", " & QuoteString(sDropSql) & ", 1) " & _
        "ON CONFLICT (table_sql) DO UPDATE SET owners = owners + 1"
End Sub

'--- more to drop with sTableSql (a temp FTS index over it), nothing when no rowset owns it
Public Sub SqliteAddTableDrop(ByVal hDb As LongPtr, sTableSql As String, sDropSql As String)
    SqliteExecQuiet hDb, "UPDATE " & STR_OWNED_TABLE & " SET drop_sql = drop_sql || " & QuoteString(";" & sDropSql) & " WHERE table_sql = " & QuoteString(sTableSql)
End Sub

'--- called from Class_Terminate of a rowset so no error handler
Public Sub SqliteReleaseTableOwner(ByVal hDb As LongPtr, sTableSql As String)
    SqliteExecQuiet hDb, "UPDATE " & STR_OWNED_TABLE & " SET owners = owners - 1 WHERE table_sql = " & QuoteString(sTableSql)
End Sub

'--- drops the tables no rowset owns any more and returns them in aTables, a drop a reading statement blocks (SQLITE_LOCKED) stays
'--- for the next call, under the db mutex for data sources on other threads, no error handler (Class_Terminate)
Public Function SqliteDropUnownedTables(ByVal hDb As LongPtr, aTables() As String) As Long
    Dim hStmt           As LongPtr
    Dim aDrops()        As String
    Dim lCount          As Long
    Dim lIdx            As Long

    If hDb = 0 Then
        Exit Function
    End If
    Call stub_sqlite3_mutex_enter(stub_sqlite3_db_mutex(hDb))
    hStmt = SqliteTryPrepare(hDb, "SELECT table_sql, drop_sql FROM " & STR_OWNED_TABLE & " WHERE owners <= 0")
    If hStmt <> NULL_PTR Then
        Do While stub_sqlite3_step(hStmt) = SQLITE_ROW
            If lCount = 0 Then
                ReDim aTables(0 To 3) As String
                ReDim aDrops(0 To 3) As String
            ElseIf lCount > UBound(aTables) Then
                ReDim Preserve aTables(0 To 2 * lCount) As String
                ReDim Preserve aDrops(0 To 2 * lCount) As String
            End If
            aTables(lCount) = SqliteColumnText(hStmt, 0)
            aDrops(lCount) = SqliteColumnText(hStmt, 1)
            lCount = lCount + 1
        Loop
        SqliteFinalize hStmt
        '--- the reading SELECT is done before any DROP
        For lIdx = 0 To lCount - 1
            If SqliteExecQuiet(hDb, aDrops(lIdx)) = SQLITE_OK Then
                SqliteExecQuiet hDb, "DELETE FROM " & STR_OWNED_TABLE & " WHERE table_sql = " & QuoteString(aTables(lIdx))
                aTables(SqliteDropUnownedTables) = aTables(lIdx)
                SqliteDropUnownedTables = SqliteDropUnownedTables + 1
            End If
        Next
    End If
    Call stub_sqlite3_mutex_leave(stub_sqlite3_db_mutex(hDb))
End Function

Public Function SqliteQueryValue(ByVal hDb As LongPtr, sSql As String) As Variant
    Const FUNC_NAME     As String = "SqliteQueryValue"
    Dim hStmt           As LongPtr

    On Error GoTo EH
    hStmt = SqlitePrepare(hDb, sSql)
    If hStmt <> 0 Then
        If SqliteStep(hDb, hStmt) Then
            SqliteQueryValue = SqliteColumnValue(hStmt, 0)
        End If
        SqliteFinalize hStmt
    End If
    Exit Function
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Function

Public Function SqliteColumnValue(ByVal hStmt As LongPtr, ByVal lCol As Long) As Variant
    SqliteColumnValue = pvColumnTypeValue(hStmt, lCol, stub_sqlite3_column_type(hStmt, lCol))
End Function

'--- reads a column value already shaped for the column DBTYPE (dates parsed, booleans, int64), with ucsVflRc6Compat integer
'--- and real columns read what they cannot hold as NULL, date columns read the DateTime Format of the ucsVflDate bits
Public Function SqliteReadColumn(ByVal hStmt As LongPtr, ByVal lCol As Long, ByVal lDbType As Long, ByVal eFlags As UcsOsqValueFlags) As Variant
    Dim lType           As Long
    Dim vDate           As Variant
    Dim dblValue        As Double
    Dim lPtr            As LongPtr
    Dim sText           As String
    Dim uGuid           As VBGUID

    lType = stub_sqlite3_column_type(hStmt, lCol)
    If lType = SQLITE_NULL Then
        SqliteReadColumn = Null
        Exit Function
    End If
    Select Case lDbType
    Case DBTYPE_DATE, DBTYPE_DBDATE, DBTYPE_DBTIME
        If lType = SQLITE_TEXT Then
            vDate = GetDateFromText(SqliteColumnText(hStmt, lCol), eFlags)
        ElseIf lType = SQLITE_INTEGER Or lType = SQLITE_FLOAT Then
            vDate = GetDateFromNumber(stub_sqlite3_column_double(hStmt, lCol), eFlags)
        Else
            vDate = Null
        End If
        '--- DBDATE columns drop the time of day, DBTIME columns drop the date
        If IsNull(vDate) Or lDbType = DBTYPE_DATE Then
            SqliteReadColumn = vDate
        ElseIf lDbType = DBTYPE_DBDATE Then
            SqliteReadColumn = DateSerial(Year(vDate), Month(vDate), Day(vDate))
        Else
            SqliteReadColumn = TimeSerial(Hour(vDate), Minute(vDate), Second(vDate))
        End If
    Case DBTYPE_BOOL
        If lType = SQLITE_INTEGER Or lType = SQLITE_FLOAT Then
            SqliteReadColumn = (stub_sqlite3_column_double(hStmt, lCol) >= 1)
        Else
            SqliteReadColumn = pvColumnTypeValue(hStmt, lCol, lType)
        End If
    Case DBTYPE_I8
        If lType = SQLITE_INTEGER Then
            SqliteReadColumn = MakeI8Variant(stub_sqlite3_column_int64(hStmt, lCol))
        Else
            SqliteReadColumn = pvColumnTypeValue(hStmt, lCol, lType)
        End If
    Case DBTYPE_CY
        dblValue = stub_sqlite3_column_double(hStmt, lCol)
        If (lType = SQLITE_INTEGER Or lType = SQLITE_FLOAT) And Abs(dblValue) < 900000000000000# Then
            SqliteReadColumn = CCur(dblValue)
        Else
            SqliteReadColumn = pvColumnTypeValue(hStmt, lCol, lType)
        End If
    Case DBTYPE_GUID
        '--- 16-byte blobs or GUID text of older databases, both read as {XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}
        If lType = SQLITE_BLOB Then
            lPtr = stub_sqlite3_column_blob(hStmt, lCol)
            If stub_sqlite3_column_bytes(hStmt, lCol) = 16 Then
                SqliteReadColumn = GuidToString(GuidFromPtr(lPtr))
            Else
                SqliteReadColumn = SqliteColumnBlob(hStmt, lCol)
            End If
        ElseIf lType = SQLITE_TEXT Then
            sText = SqliteColumnText(hStmt, lCol)
            If TryParseGuid(sText, uGuid) Then
                SqliteReadColumn = GuidToString(uGuid)
            Else
                SqliteReadColumn = sText
            End If
        Else
            SqliteReadColumn = pvColumnTypeValue(hStmt, lCol, lType)
        End If
    Case DBTYPE_I4, DBTYPE_R8
        If (eFlags And ucsVflRc6Compat) <> 0 Then
            SqliteReadColumn = pvReadNumber(hStmt, lCol, lType, lDbType)
        Else
            SqliteReadColumn = pvColumnTypeValue(hStmt, lCol, lType)
        End If
    Case Else
        SqliteReadColumn = pvColumnTypeValue(hStmt, lCol, lType)
    End Select
End Function

Public Function SqliteColumnText(ByVal hStmt As LongPtr, ByVal lCol As Long) As String
    Dim lPtr            As LongPtr

    '--- UTF-8 is the value as stepped, column_text16 would allocate a converted copy for each call
    lPtr = stub_sqlite3_column_text(hStmt, lCol)
    If lPtr <> NULL_PTR Then
        SqliteColumnText = Utf8ToString(lPtr, Bytes:=stub_sqlite3_column_bytes(hStmt, lCol))
    End If
End Function

Public Function SqliteColumnBlob(ByVal hStmt As LongPtr, ByVal lCol As Long) As Byte()
    Dim lPtr            As LongPtr
    Dim lSize           As Long
    Dim baValue()       As Byte

    lPtr = stub_sqlite3_column_blob(hStmt, lCol)
    lSize = stub_sqlite3_column_bytes(hStmt, lCol)
    If lSize > 0 Then
        ReDim baValue(0 To lSize - 1) As Byte
        Call CopyMemory(baValue(0), ByVal lPtr, lSize)
    Else
        baValue = vbNullString
    End If
    SqliteColumnBlob = baValue
End Function

Public Function SqliteColumnName(ByVal hStmt As LongPtr, ByVal lCol As Long) As String
    SqliteColumnName = ToString(stub_sqlite3_column_name16(hStmt, lCol))
End Function

Public Function SqliteColumnDeclType(ByVal hStmt As LongPtr, ByVal lCol As Long) As String
    SqliteColumnDeclType = ToString(stub_sqlite3_column_decltype16(hStmt, lCol))
End Function

Public Sub SqliteReset(ByVal hStmt As LongPtr)
    If hStmt <> 0 Then
        Call stub_sqlite3_reset(hStmt)
    End If
End Sub

Public Function SqliteGetChanges(ByVal hDb As LongPtr) As Double
    SqliteGetChanges = stub_sqlite3_changes(hDb)
End Function

Public Function SqliteGetTotalChanges(ByVal hDb As LongPtr) As Long
    SqliteGetTotalChanges = stub_sqlite3_total_changes(hDb)
End Function

Public Function SqliteGetVersion() As String
    SqliteGetVersion = Utf8ToString(stub_sqlite3_libversion())
End Function

Public Function SqliteIsAutoCommit(ByVal hDb As LongPtr) As Boolean
    SqliteIsAutoCommit = (stub_sqlite3_get_autocommit(hDb) <> 0)
End Function

Public Sub SqliteSetTempDirectory(sPath As String)
    Const SQLITE_WIN32_TEMP_DIRECTORY_TYPE      As Long = 2

    Call stub_sqlite3_win32_set_directory16(SQLITE_WIN32_TEMP_DIRECTORY_TYPE, StrPtr(sPath))
End Sub

Public Function SqliteBindVariant(ByVal hStmt As LongPtr, ByVal lIndex As Long, vValue As Variant) As Long
    Const VT_I8         As Long = 20
    Dim cyValue         As Currency
    Dim sText           As String
    Dim baBuf()         As Byte

    '--- text and blobs are bound SQLITE_TRANSIENT so SQLite copies them
    Select Case VarType(vValue)
    Case vbNull, vbEmpty
        SqliteBindVariant = stub_sqlite3_bind_null(hStmt, lIndex)
    Case vbBoolean
        SqliteBindVariant = stub_sqlite3_bind_int(hStmt, lIndex, IIf(vValue, 1, 0))
    Case vbByte, vbInteger, vbLong
        SqliteBindVariant = stub_sqlite3_bind_int(hStmt, lIndex, CLng(vValue))
    Case vbCurrency, vbDecimal
        If vValue = Int(vValue) And Abs(vValue) < 9.2E+18 Then
            SqliteBindVariant = pvBindInt64(hStmt, lIndex, CDec(vValue))
        Else
            SqliteBindVariant = stub_sqlite3_bind_double(hStmt, lIndex, CDbl(vValue))
        End If
    Case VT_I8
        '--- VB6 cannot touch a VT_I8 variant, its raw 8 bytes are the int64 (Currency bits)
        Call CopyMemory(cyValue, ByVal VarPtr(vValue) + 8, 8)
        SqliteBindVariant = stub_sqlite3_bind_int64(hStmt, lIndex, cyValue)
    Case vbDate
        sText = Format$(vValue, "yyyy-mm-dd hh\:nn\:ss")
        SqliteBindVariant = stub_sqlite3_bind_text16(hStmt, lIndex, StrPtr(sText), LenB(sText), SQLITE_TRANSIENT)
    Case vbSingle, vbDouble
        SqliteBindVariant = stub_sqlite3_bind_double(hStmt, lIndex, CDbl(vValue))
    Case vbByte + vbArray
        baBuf = vValue
        If UBound(baBuf) >= LBound(baBuf) Then
            SqliteBindVariant = stub_sqlite3_bind_blob(hStmt, lIndex, VarPtr(baBuf(LBound(baBuf))), UBound(baBuf) - LBound(baBuf) + 1, SQLITE_TRANSIENT)
        Else
            SqliteBindVariant = stub_sqlite3_bind_zeroblob(hStmt, lIndex, 0)
        End If
    Case Else
        sText = CStr(vValue)
        If LenB(sText) = 0 Then
            '--- a NULL text pointer would bind SQL NULL instead of an empty string
            sText = vbNullChar
            SqliteBindVariant = stub_sqlite3_bind_text16(hStmt, lIndex, StrPtr(sText), 0, SQLITE_TRANSIENT)
        Else
            SqliteBindVariant = stub_sqlite3_bind_text16(hStmt, lIndex, StrPtr(sText), LenB(sText), SQLITE_TRANSIENT)
        End If
    End Select
End Function

'--- the value of a column whose SQLite type lType was already read
Private Function pvColumnTypeValue(ByVal hStmt As LongPtr, ByVal lCol As Long, ByVal lType As Long) As Variant
    Dim cyValue         As Currency

    Select Case lType
    Case SQLITE_INTEGER
        cyValue = stub_sqlite3_column_int64(hStmt, lCol)
        If cyValue >= -214748.3648@ And cyValue <= 214748.3647@ Then
            pvColumnTypeValue = CLng(cyValue * 10000)
        Else
            pvColumnTypeValue = CDec(cyValue) * 10000
        End If
    Case SQLITE_FLOAT
        pvColumnTypeValue = stub_sqlite3_column_double(hStmt, lCol)
    Case SQLITE_TEXT
        pvColumnTypeValue = SqliteColumnText(hStmt, lCol)
    Case SQLITE_BLOB
        pvColumnTypeValue = SqliteColumnBlob(hStmt, lCol)
    Case Else
        pvColumnTypeValue = Null
    End Select
End Function

'--- the number of an integer or real column, NULL for what it cannot hold: text that is not a number, blobs, numbers past a Long
Private Function pvReadNumber(ByVal hStmt As LongPtr, ByVal lCol As Long, ByVal lType As Long, ByVal lDbType As Long) As Variant
    If lType = SQLITE_TEXT Then
        pvReadNumber = ParseNumberText(SqliteColumnText(hStmt, lCol))
    ElseIf lType = SQLITE_BLOB Then
        pvReadNumber = Null
    Else
        pvReadNumber = pvColumnTypeValue(hStmt, lCol, lType)
    End If
    If lDbType = DBTYPE_I4 And Not IsNull(pvReadNumber) Then
        If pvReadNumber < -2147483648.5 Or pvReadNumber >= 2147483647.5 Then
            pvReadNumber = Null
        End If
    End If
End Function
Private Function pvBindInt64(ByVal hStmt As LongPtr, ByVal lIndex As Long, vValue As Variant) As Long
#If Win64 Then
    pvBindInt64 = stub_sqlite3_bind_int64(hStmt, lIndex, CLngLng(vValue))
#Else
    '--- the x86 declare types the int64 as Currency (raw bits = value * 10000)
    pvBindInt64 = stub_sqlite3_bind_int64(hStmt, lIndex, CCur(vValue / 10000))
#End If
End Function

'--- progress handler of SqliteSetTimeout, non-zero interrupts the statement
Private Function pvProgressHandler(ByVal lArg As LongPtr) As Long
    Dim cyNow           As Currency

    Call QueryPerformanceCounter(cyNow)
    If cyNow >= m_cyDeadline Then
        m_bTimedOut = True
        pvProgressHandler = 1
    End If
End Function

Private Function pvAddr(ByVal lFuncPtr As LongPtr) As LongPtr
    pvAddr = lFuncPtr
End Function

Private Function pvHasClientData() As Boolean
    If m_lVersionNumber = 0 Then
        m_lVersionNumber = stub_sqlite3_libversion_number()
    End If
    pvHasClientData = (m_lVersionNumber >= LNG_CLIENTDATA_VERSION)
End Function

'--- count 1 for the handle's owner, freed by SQLite with CoTaskMemFree when the connection closes
Private Function pvAllocRefs(ByVal Owned As Boolean) As LongPtr
    pvAllocRefs = AllocMem(LNG_REFS_SIZE)
    Call PokeLong(pvAllocRefs + OFS_REFS_COUNT, 1)
    Call PokeLong(pvAllocRefs + OFS_REFS_FLAGS, IIf(Owned, ucsHflOwned, 0))
End Function

'--- ext/misc/regexp.c is linked into the static build and into no winsqlite3.dll, which has to export its init
Private Function pvHasRegexp() As Boolean
    Const GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT As Long = 2
    Const GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS As Long = 4
    Dim hModule         As LongPtr

    '--- the module with the code of SQLite, the DLL or EXE itself in the static build
    If GetModuleHandleEx(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS Or GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT, stub_sqlite3_libversion(), hModule) = 0 Then
        Exit Function
    End If
    If hModule <> GetModuleHandle(StrPtr("winsqlite3")) Then
        pvHasRegexp = True
    Else
        pvHasRegexp = (GetProcAddress(hModule, "sqlite3_regexp_init") <> 0)
    End If
End Function

Private Function pvGetRefs(ByVal hDb As LongPtr) As LongPtr
    Dim baName()        As Byte

    baName = ToUtf8Array(STR_REFS_CLIENTDATA)
    pvGetRefs = stub_sqlite3_get_clientdata(hDb, VarPtr(baName(0)))
End Function

Private Function pvSetRefs(ByVal hDb As LongPtr, ByVal lRefsPtr As LongPtr) As Long
    Dim baName()        As Byte

    If m_lFreeMemPtr = 0 Then
        m_lFreeMemPtr = GetProcAddress(GetModuleHandle(StrPtr("ole32")), "CoTaskMemFree")
        If m_lFreeMemPtr = 0 Then
            pvSetRefs = SQLITE_ERROR
            Exit Function
        End If
    End If
    baName = ToUtf8Array(STR_REFS_CLIENTDATA)
    pvSetRefs = stub_sqlite3_set_clientdata(hDb, VarPtr(baName(0)), lRefsPtr, m_lFreeMemPtr)
End Function

'--- a wrong Password reads page 1 as zeros so SQLite finds no database, a new file gets the page size and reserve of eFormat
Private Sub pvPrepareCipher(ByVal hDb As LongPtr, sFile As String, ByVal bReadOnly As Boolean, ByVal eFormat As UcsOsqCipherFormat)
    Const SQLITE_NOTADB                         As Long = 26
    Const SQLITE_FCNTL_RESERVE_BYTES            As Long = 38
    Dim lResult         As Long
    Dim baMain()        As Byte
    Dim lReserve        As Long

    CipherBindHandle hDb
    lResult = SqliteExecQuiet(hDb, "SELECT count(*) FROM sqlite_master")
    If (lResult And &HFF&) = SQLITE_NOTADB Then
        On Error GoTo 0
        Err.Raise E_FAIL, , "Cannot open " & sFile & ": wrong Password or Encryption (file is not a database)"
    ElseIf lResult <> SQLITE_OK Then
        On Error GoTo 0
        Err.Raise E_FAIL, , "Cannot open " & sFile & ": " & SqliteGetError(hDb, lResult)
    End If
    If bReadOnly Then
        Exit Sub
    End If
    If SqliteQueryValue(hDb, "PRAGMA page_count") <> 0 Then
        Exit Sub
    End If
    SqliteExec hDb, "PRAGMA page_size = " & CipherGetPageSize(eFormat)
    baMain = ToUtf8Array("main")
    lReserve = CipherGetReserve(eFormat)
    lResult = stub_sqlite3_file_control(hDb, VarPtr(baMain(0)), SQLITE_FCNTL_RESERVE_BYTES, VarPtr(lReserve))
    If lResult <> SQLITE_OK Then
        On Error GoTo 0
        Err.Raise E_FAIL, , "Cannot set the reserved bytes of " & sFile & ": " & lResult
    End If
End Sub

'--- a busy function stays registered (SQLite refuses), called from Class_Terminate so no error handler
Private Sub pvUnregisterFunctions(ByVal hDb As LongPtr)
    Dim vName           As Variant
    Dim baName()        As Byte

    For Each vName In Array(STR_SORTKEY_FUNCTION, STR_GUID_FUNCTION, STR_GUID_STR_FUNCTION)
        baName = ToUtf8Array(CStr(vName))
        Call stub_sqlite3_create_function_v2(hDb, VarPtr(baName(0)), 1, SQLITE_UTF16LE Or SQLITE_DETERMINISTIC, 0, 0, 0, 0, 0)
    Next
End Sub

'--- osq_sortkey(text): BLOB that sorts and compares like CompareString with ADO's client cursor flags
'--- (user locale, case, kana type and width ignored), NULL stays NULL
Private Sub pvSortKeyFunc(ByVal hContext As LongPtr, ByVal lArgCount As Long, ByVal lArgsPtr As LongPtr)
    '--- locales
    Const LOCALE_USER_DEFAULT                   As Long = &H400
    '--- LCMapString flags
    Const NORM_IGNORECASE                       As Long = &H1
    Const LCMAP_SORTKEY                         As Long = &H400
    Const NORM_IGNOREKANATYPE                   As Long = &H10000
    Const NORM_IGNOREWIDTH                      As Long = &H20000
    Const MAP_FLAGS                             As Long = LCMAP_SORTKEY Or NORM_IGNORECASE Or NORM_IGNOREKANATYPE Or NORM_IGNOREWIDTH
    Dim hValue          As LongPtr
    Dim lChars          As Long
    Dim lTextPtr        As LongPtr
    Dim lSize           As Long

    On Error GoTo EH
    hValue = PeekPtr(lArgsPtr)
    If stub_sqlite3_value_type(hValue) = SQLITE_NULL Then
        stub_sqlite3_result_null hContext
        Exit Sub
    End If
    lTextPtr = stub_sqlite3_value_text16(hValue)
    lChars = stub_sqlite3_value_bytes16(hValue) \ 2
    If lChars = 0 Then
        stub_sqlite3_result_zeroblob hContext, 0
        Exit Sub
    End If
    '--- one call while the key fits the buffer, sizing it first otherwise
    If m_lSortKeySize < 8 * lChars + 64 Then
        m_lSortKeySize = 8 * lChars + 64
        ReDim m_baSortKey(0 To m_lSortKeySize - 1) As Byte
    End If
    lSize = LCMapString(LOCALE_USER_DEFAULT, MAP_FLAGS, lTextPtr, lChars, VarPtr(m_baSortKey(0)), m_lSortKeySize)
    If lSize = 0 Then
        m_lSortKeySize = LCMapString(LOCALE_USER_DEFAULT, MAP_FLAGS, lTextPtr, lChars, 0, 0)
        ReDim m_baSortKey(0 To m_lSortKeySize - 1) As Byte
        lSize = LCMapString(LOCALE_USER_DEFAULT, MAP_FLAGS, lTextPtr, lChars, VarPtr(m_baSortKey(0)), m_lSortKeySize)
    End If
    stub_sqlite3_result_blob hContext, VarPtr(m_baSortKey(0)), lSize, SQLITE_TRANSIENT
    Exit Sub
EH:
    stub_sqlite3_result_null hContext
End Sub

'--- regexp(pattern, text) of VBScript.RegExp: 1 when text has a match, a leading (?i) ignores case, NULL for a NULL
'--- argument, an invalid pattern fails the statement
Private Sub pvRegexpFunc(ByVal hContext As LongPtr, ByVal lArgCount As Long, ByVal lArgsPtr As LongPtr)
    Dim hPattern        As LongPtr
    Dim hText           As LongPtr
    Dim sPattern        As String
    Dim bIgnoreCase     As Boolean
    Dim sText           As String
    Dim sError          As String

    On Error GoTo EH
    hPattern = PeekPtr(lArgsPtr)
    hText = PeekPtr(lArgsPtr + PTR_SIZE)
    If stub_sqlite3_value_type(hPattern) = SQLITE_NULL Or stub_sqlite3_value_type(hText) = SQLITE_NULL Then
        stub_sqlite3_result_null hContext
        Exit Sub
    End If
    sPattern = ToString(stub_sqlite3_value_text16(hPattern), Bytes:=stub_sqlite3_value_bytes16(hPattern))
    '--- the compiled expression stays while the pattern does, as for every row of a filter
    If m_oRegexp Is Nothing Or sPattern <> m_sRegexpPattern Then
        bIgnoreCase = (Left$(sPattern, Len(STR_REGEXP_IGNORECASE)) = STR_REGEXP_IGNORECASE)
        Set m_oRegexp = CreateObject("VBScript.RegExp")
        m_oRegexp.IgnoreCase = bIgnoreCase
        m_oRegexp.Pattern = IIf(bIgnoreCase, Mid$(sPattern, Len(STR_REGEXP_IGNORECASE) + 1), sPattern)
        m_sRegexpPattern = sPattern
    End If
    sText = ToString(stub_sqlite3_value_text16(hText), Bytes:=stub_sqlite3_value_bytes16(hText))
    stub_sqlite3_result_int hContext, IIf(m_oRegexp.Test(sText), 1, 0)
    Exit Sub
EH:
    '--- VBScript.RegExp leaves the description of its pattern errors empty
    If Err.Number >= ERR_REGEXP_FIRST And Err.Number <= ERR_REGEXP_LAST Then
        sError = "regexp: " & Choose(Err.Number - ERR_REGEXP_FIRST + 1, "syntax error", "unexpected quantifier", "expected ']'", "expected ')'", _
            "invalid range in character set") & " in " & sPattern
    Else
        sError = "regexp: " & Err.Description
    End If
    Set m_oRegexp = Nothing
    stub_sqlite3_result_error16 hContext, StrPtr(sError), LenB(sError)
End Sub

'--- osq_guid(x): the 16-byte blob GUID columns hold for GUID text (braces optional) or such a blob, NULL otherwise
Private Sub pvGuidFunc(ByVal hContext As LongPtr, ByVal lArgCount As Long, ByVal lArgsPtr As LongPtr)
    Dim uGuid           As VBGUID

    On Error GoTo EH
    If pvGetGuidArg(PeekPtr(lArgsPtr), uGuid) Then
        stub_sqlite3_result_blob hContext, VarPtr(uGuid), 16, SQLITE_TRANSIENT
    Else
        stub_sqlite3_result_null hContext
    End If
    Exit Sub
EH:
    stub_sqlite3_result_null hContext
End Sub

'--- osq_guid_str(x): {XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX} of a 16-byte GUID blob or of GUID text, NULL otherwise
Private Sub pvGuidStrFunc(ByVal hContext As LongPtr, ByVal lArgCount As Long, ByVal lArgsPtr As LongPtr)
    Dim uGuid           As VBGUID
    Dim sText           As String

    On Error GoTo EH
    If pvGetGuidArg(PeekPtr(lArgsPtr), uGuid) Then
        sText = GuidToString(uGuid)
        stub_sqlite3_result_text16 hContext, StrPtr(sText), LenB(sText), SQLITE_TRANSIENT
    Else
        stub_sqlite3_result_null hContext
    End If
    Exit Sub
EH:
    stub_sqlite3_result_null hContext
End Sub

Private Function pvGetGuidArg(ByVal hValue As LongPtr, uGuid As VBGUID) As Boolean
    Dim lPtr            As LongPtr

    Select Case stub_sqlite3_value_type(hValue)
    Case SQLITE_BLOB
        lPtr = stub_sqlite3_value_blob(hValue)
        If stub_sqlite3_value_bytes(hValue) = 16 Then
            uGuid = GuidFromPtr(lPtr)
            pvGetGuidArg = True
        End If
    Case SQLITE_TEXT
        lPtr = stub_sqlite3_value_text16(hValue)
        pvGetGuidArg = TryParseGuid(ToString(lPtr, Bytes:=stub_sqlite3_value_bytes16(hValue)), uGuid)
    End Select
End Function