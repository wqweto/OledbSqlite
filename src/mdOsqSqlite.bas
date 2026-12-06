Attribute VB_Name = "mdOsqSqlite"
'=========================================================================
'
' OledbSqlite
' Thin helpers over the stub_sqlite3_* declares
'
' SqliteOpen initializes SQLite (the release build omits autoinit), opens
' the file as UTF-8 (URI names allowed) and registers the SQL functions
' osq_sortkey(text) (a CompareString sort key, so ORDER BY and comparisons
' match ADO's client cursor), osq_guid(x) and osq_guid_str(x). Prepare,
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
' API
'=========================================================================

Private Declare Function LCMapString Lib "kernel32" Alias "LCMapStringW" (ByVal Locale As Long, ByVal dwMapFlags As Long, ByVal lpSrcStr As LongPtr, ByVal cchSrc As Long, ByVal lpDestStr As LongPtr, ByVal cchDest As Long) As Long

'=========================================================================
' Constants and member variables
'=========================================================================

Public Const STR_SORTKEY_FUNCTION       As String = "osq_sortkey"
Public Const STR_GUID_FUNCTION          As String = "osq_guid"
Public Const STR_GUID_STR_FUNCTION      As String = "osq_guid_str"

Private m_baSortKey()               As Byte
Private m_lSortKeySize              As Long

'=========================================================================
' Error management
'=========================================================================

Private Sub RaiseError(sFunction As String)
    PopRaiseError PushError, STR_MODULE_NAME, sFunction
End Sub

'=========================================================================
' Functions
'=========================================================================

Public Function SqliteOpen(sFile As String, ByVal bReadOnly As Boolean) As LongPtr
    Const FUNC_NAME     As String = "SqliteOpen"
    Dim baFile()        As Byte
    Dim lFlags          As Long
    Dim hDb             As LongPtr
    Dim lResult         As Long
    Dim sError          As String
    Dim vFunctions      As Variant
    Dim lIdx            As Long
    Dim baName()        As Byte

    On Error GoTo EH
    baFile = ToUtf8Array(sFile)
    If bReadOnly Then
        lFlags = SQLITE_OPEN_READONLY
    Else
        lFlags = SQLITE_OPEN_READWRITE Or SQLITE_OPEN_CREATE
    End If
    '--- the SQLite of the release DLL is built with SQLITE_OMIT_AUTOINIT, a no-op once initialized
    lResult = stub_sqlite3_initialize()
    If lResult <> SQLITE_OK Then
        On Error GoTo 0
        Err.Raise E_FAIL, , "Cannot initialize SQLite: " & lResult
    End If
    lResult = stub_sqlite3_open_v2(VarPtr(baFile(0)), VarPtr(hDb), lFlags Or SQLITE_OPEN_URI, 0)
    If lResult <> SQLITE_OK Then
        sError = SqliteGetError(hDb, lResult)
        If hDb <> 0 Then
            Call stub_sqlite3_close_v2(hDb)
        End If
        On Error GoTo 0
        Err.Raise E_FAIL, , "Cannot open " & sFile & ": " & sError
    End If
    '--- views compare and sort text by the sort key of ADO's client cursor, GUID columns hold 16-byte blobs
    vFunctions = Array(STR_SORTKEY_FUNCTION, pvAddr(AddressOf pvSortKeyFunc), STR_GUID_FUNCTION, pvAddr(AddressOf pvGuidFunc), _
        STR_GUID_STR_FUNCTION, pvAddr(AddressOf pvGuidStrFunc))
    For lIdx = 0 To UBound(vFunctions) Step 2
        baName = ToUtf8Array(CStr(vFunctions(lIdx)))
        lResult = stub_sqlite3_create_function_v2(hDb, VarPtr(baName(0)), 1, SQLITE_UTF16LE Or SQLITE_DETERMINISTIC, 0, vFunctions(lIdx + 1), 0, 0, 0)
        If lResult <> SQLITE_OK Then
            sError = SqliteGetError(hDb, lResult)
            Call stub_sqlite3_close_v2(hDb)
            On Error GoTo 0
            Err.Raise E_FAIL, , "Cannot register " & vFunctions(lIdx) & ": " & sError
        End If
    Next
    SqliteOpen = hDb
    Exit Function
EH:
    RaiseError FUNC_NAME
End Function

Public Sub SqliteClose(ByVal hDb As LongPtr)
    If hDb <> 0 Then
        Call stub_sqlite3_close_v2(hDb)
    End If
End Sub

Public Function SqliteGetError(ByVal hDb As LongPtr, Optional ByVal ErrCode As Long) As String
    If hDb <> 0 Then
        SqliteGetError = StrFromPtrW(stub_sqlite3_errmsg16(hDb))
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
        Err.Raise SqliteGetHResult(lResult), , SqliteGetError(hDb, lResult)
    End Select
End Function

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

Public Sub SqliteExecQuiet(ByVal hDb As LongPtr, sSql As String)
    Dim baSql()         As Byte

    If hDb = 0 Then
        Exit Sub
    End If
    baSql = ToUtf8Array(sSql)
    Call stub_sqlite3_exec(hDb, VarPtr(baSql(0)), 0, 0, 0)
End Sub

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

'--- reads a column value already shaped for the column DBTYPE (dates parsed, booleans, int64)
Public Function SqliteReadColumn(ByVal hStmt As LongPtr, ByVal lCol As Long, ByVal lDbType As Long) As Variant
    Dim lType           As Long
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
    Case DBTYPE_DATE
        If lType = SQLITE_TEXT Then
            SqliteReadColumn = ParseIsoDate(SqliteColumnText(hStmt, lCol))
        ElseIf lType = SQLITE_INTEGER Or lType = SQLITE_FLOAT Then
            dblValue = stub_sqlite3_column_double(hStmt, lCol)
            If dblValue > -657435 And dblValue < 2958466 Then
                SqliteReadColumn = CDate(dblValue)
            Else
                SqliteReadColumn = Null
            End If
        Else
            SqliteReadColumn = Null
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
    Case Else
        SqliteReadColumn = pvColumnTypeValue(hStmt, lCol, lType)
    End Select
End Function

Public Function SqliteColumnText(ByVal hStmt As LongPtr, ByVal lCol As Long) As String
    Dim lPtr            As LongPtr

    '--- UTF-8 is the value as stepped, column_text16 would allocate a converted copy for each call
    lPtr = stub_sqlite3_column_text(hStmt, lCol)
    If lPtr <> NULL_PTR Then
        SqliteColumnText = StrFromPtrUtf8Len(lPtr, stub_sqlite3_column_bytes(hStmt, lCol))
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
        Call ApiCopyMemory(VarPtr(baValue(0)), lPtr, lSize)
    Else
        baValue = vbNullString
    End If
    SqliteColumnBlob = baValue
End Function

Public Function SqliteColumnName(ByVal hStmt As LongPtr, ByVal lCol As Long) As String
    SqliteColumnName = StrFromPtrW(stub_sqlite3_column_name16(hStmt, lCol))
End Function

Public Function SqliteColumnDeclType(ByVal hStmt As LongPtr, ByVal lCol As Long) As String
    SqliteColumnDeclType = StrFromPtrW(stub_sqlite3_column_decltype16(hStmt, lCol))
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
    SqliteGetVersion = StrFromPtrUtf8(stub_sqlite3_libversion())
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
        Call ApiCopyMemory(VarPtr(cyValue), VarPtr(vValue) + 8, 8)
        SqliteBindVariant = stub_sqlite3_bind_int64(hStmt, lIndex, cyValue)
    Case vbDate
        sText = Format$(vValue, "yyyy-mm-dd hh:nn:ss")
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

Private Function pvBindInt64(ByVal hStmt As LongPtr, ByVal lIndex As Long, vValue As Variant) As Long
#If Win64 Then
    pvBindInt64 = stub_sqlite3_bind_int64(hStmt, lIndex, CLngLng(vValue))
#Else
    '--- the x86 declare types the int64 as Currency (raw bits = value * 10000)
    pvBindInt64 = stub_sqlite3_bind_int64(hStmt, lIndex, CCur(vValue / 10000))
#End If
End Function

Private Function pvAddr(ByVal lFuncPtr As LongPtr) As LongPtr
    pvAddr = lFuncPtr
End Function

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
        pvGetGuidArg = TryParseGuid(StrFromPtrWLen(lPtr, stub_sqlite3_value_bytes16(hValue)), uGuid)
    End Select
End Function