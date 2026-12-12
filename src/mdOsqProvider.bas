Attribute VB_Name = "mdOsqProvider"
'=========================================================================
'
' OledbSqlite
' Opens a SQLite database as a standard ADODB.Connection without any
' registered OLE DB provider
'
' SqliteOpenConnection creates our data source with the file, the mode and
' the whole connection string as DBINIT properties, initializes it, opens
' a session and hands both to ADO through
' IADOConnectionConstruction15.WrapDSOandSession. ADO takes over these
' references without AddRef, so they are not released here.
' SqliteStartTrace logs every OLE DB call to a file. The Provider class of
' the DLL forwards its global methods here, and the EXE projects that
' compile the sources in call these directly.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "mdOsqProvider"

'=========================================================================
' Functions
'=========================================================================

'=========================================================================
' SqliteOpenConnection
'
' sConnStr is a list of Key=Value pairs separated by ; as in OLE DB init strings:
' keys are case-insensitive, the last of repeated keys wins, values may be quoted
' with "" or '' (needed for ; or leading/trailing spaces) and a doubled quote
' inside a quoted value is a literal one i.e. Data Source='C:\It''s\x.db'.
' A string without any = is a bare database file name with no options.
'
'   Data Source     -- database file name, required unless hDB (aliases
'                      Database, DataSource, Filename)
'   hDB             -- sqlite3* of an open connection to share instead of a file
'                      (alias Database Handle), e.g. the Database Handle property
'                      of another connection or a handle of the same SQLite
'                      library from any thread; file name and read-only come
'                      from it, the PRAGMA options below apply only when given,
'                      it closes with the last connection on it and never when
'                      other code opened it; decimal, &H... or 0x... hex
'   Mode            -- ReadWriteCreate (default) creates a missing file, ReadWrite
'                      fails on it, ReadOnly (or Read) opens the file read-only
'   Cache Size      -- page cache of the main database in MB (default 100), the
'                      temp database (snapshots) gets another 20% of it
'   Temp Directory  -- folder for SQLite temp files (default system temp folder)
'   Cursor Cache Rows -- rows cached by server-side cursors (default 1000, in
'                      blocks of 100, at least 2 blocks)
'   Busy Timeout    -- wait in seconds (fractions too) on a locked database
'                      (default 5)
'   Command Timeout -- cn.CommandTimeout in whole seconds (default ADO's 30), past
'                      it Execute stops with "Query timeout expired", 0 for none
'   Text Column Size -- size of TEXT columns without CHAR(n) (default 0 i.e.
'                      reported as long text/memo fields)
'   Journal Mode    -- PRAGMA journal_mode set on read/write connections i.e. WAL,
'                      DELETE, TRUNCATE, PERSIST, MEMORY or OFF (default none i.e.
'                      the file keeps its mode, WAL stays set in the file)
'   Page Size       -- PRAGMA page_size of a new (empty) file, a power of two
'                      from 512 to 65536 (default SQLite's 4096, 8192 with RC6
'                      Compat as in RC6), not with Password
'   Synchronous     -- PRAGMA synchronous i.e. OFF, NORMAL, FULL or EXTRA
'                      (default none i.e. SQLite's FULL)
'   Locking Mode    -- PRAGMA locking_mode i.e. NORMAL or EXCLUSIVE (default none)
'   Foreign Keys    -- True or False sets PRAGMA foreign_keys, empty (default)
'                      leaves it as it is, as in Microsoft.Data.Sqlite
'   DateTime Format -- how dates are stored, as in System.Data.SQLite: ISO8601
'                      (default), UnixEpoch, JulianDay, Ticks, InvariantCulture or
'                      CurrentCulture; ISO 8601 text is read in all of them
'   Binary GUID     -- True (default) stores GUID columns as 16-byte blobs, False
'                      as {...} text; both are read
'   Integer As BigInt -- True reports INT/INTEGER columns as adBigInt
'   RC6 Compat      -- True adds the collations and SQL functions of RC6's
'                      cConnection (NOCASE, Latin, lower, like, round, the VB
'                      functions etc.) for databases RC6 made, untyped columns
'                      typed by their first value (adVariant without one) and
'                      all columns writable, not with hDB, whose connection
'                      is RC6 Compat when the handle's owner is
'   Regexp Engine   -- the regexp() of the REGEXP operator and of REGEXP(...)
'                      filters: Auto (default) SQLite's ext/misc/regexp.c in
'                      the static build or else VBScript.RegExp, Builtin only
'                      the former, VBScript only the latter (a leading (?i)
'                      ignores case), not with hDB
'   Password        -- opens or creates the file encrypted in SQLCipher's format
'                      (mdOsqCipher), not with hDB or Journal Mode=WAL, masked
'                      in the trace; PRAGMA rekey = 'new' changes it in place
'   Encryption      -- which SQLCipher version's file format the Password
'                      encrypts with: SQLCipher4 (default), SQLCipher3,
'                      SQLCipher2 or SQLCipher1 (sqlite3mc's legacy=4..1); an
'                      existing file opens only with the version it was made in
'
' Example: Data Source="C:\Data\test.db";Mode=ReadOnly;Cache Size=200
'          hDB=12345678 (shares cn.Properties("Database Handle").Value of a cn)
'
'=========================================================================
Public Function SqliteOpenConnection(sConnStr As String) As ADODB.Connection
    Const FUNC_NAME     As String = "SqliteOpenConnection"
    Dim sFileName       As String
    Dim sMode           As String
    Dim lMode           As Long
    Dim sTimeout        As String
    Dim lTimeout        As Long
    Dim oDataSource     As cOsqDataSource
    Dim hResult         As Long
    Dim lDsoPtr         As LongPtr
    Dim uIid            As VBGUID
    Dim lSessionPtr     As LongPtr
    Dim oConn           As ADODB.Connection
    Dim pConstruct      As IADOConnectionConstruction15
    Dim vErr            As Variant

    TraceLog "SqliteOpenConnection " & MaskConnStrOption(sConnStr, STR_PASSWORD_KEYS)
    '--- no Key=Value pair at all is a bare file name
    If InStr(sConnStr, "=") = 0 Then
        sFileName = sConnStr
    Else
        sFileName = GetConnStrOption(sConnStr, "datasource|database|filename")
    End If
    If LenB(sFileName) = 0 And LenB(GetConnStrOption(sConnStr, "hdb|databasehandle")) = 0 Then
        On Error GoTo 0
        Err.Raise E_INVALIDARG, , "Data Source or hDB missing in the connection string"
    End If
    sMode = GetConnStrOption(sConnStr, "mode")
    Select Case LCase$(sMode)
    Case "read", "readonly"
        lMode = DB_MODE_READ
    Case vbNullString, "readwrite", "readwritecreate"
        lMode = DB_MODE_READWRITE
    Case Else
        On Error GoTo 0
        Err.Raise E_INVALIDARG, , "Invalid Mode " & sMode & " (expected ReadWriteCreate, ReadWrite or ReadOnly)"
    End Select
    '--- cn.CommandTimeout, which ADO hands to every command of the connection
    sTimeout = GetConnStrOption(sConnStr, "commandtimeout")
    lTimeout = -1
    If LenB(sTimeout) <> 0 Then
        If sTimeout Like "*[!0-9]*" Or Len(sTimeout) > 9 Then
            On Error GoTo 0
            Err.Raise E_INVALIDARG, , "Invalid Command Timeout " & sTimeout & " (expected whole seconds, 0 for none)"
        End If
        lTimeout = CLng(sTimeout)
    End If
    On Error GoTo EH
    RegisterProviderClass
    Set oDataSource = New cOsqDataSource
    With oDataSource.frProps
        .frValue(ucsPsDbInit, DBPROP_INIT_DATASOURCE) = sFileName
        .frValue(ucsPsDbInit, DBPROP_INIT_MODE) = lMode
        .frValue(ucsPsDbInit, DBPROP_INIT_PROVIDERSTRING) = sConnStr
    End With
    hResult = oDataSource.frInitialize()
    pvCheckResult hResult
    lDsoPtr = oDataSource.frGetUnknown()
    uIid = GuidFromString(STR_IID_IUnknown)
    hResult = oDataSource.frCreateSession(0, VarPtr(uIid), VarPtr(lSessionPtr))
    pvCheckResult hResult
    Set oConn = New ADODB.Connection
    Set pConstruct = oConn
    TraceLog "WrapDSOandSession"
    hResult = pConstruct.WrapDSOandSession(lDsoPtr, lSessionPtr)
    TraceLog "WrapDSOandSession -> " & GetHResultName(hResult)
    pvCheckResult hResult
    '--- ADO takes over both references without AddRef, releasing them would free the objects under it
    lDsoPtr = NULL_PTR
    lSessionPtr = NULL_PTR
    If lTimeout >= 0 Then
        oConn.CommandTimeout = lTimeout
    End If
    Set SqliteOpenConnection = oConn
QH:
    UnkRelease lSessionPtr
    UnkRelease lDsoPtr
    Exit Function
EH:
    vErr = PushError
    UnkRelease lSessionPtr
    UnkRelease lDsoPtr
    PopRaiseError vErr, STR_MODULE_NAME, FUNC_NAME
End Function

Public Sub SqliteStartTrace(sFileName As String)
    TraceStart sFileName
End Sub

Private Sub pvCheckResult(ByVal hResult As Long)
    Dim sDescription    As String

    If hResult >= 0 Then
        Exit Sub
    End If
    sDescription = GetComErrorDescription()
    If LenB(sDescription) = 0 Then
        sDescription = GetSystemMessage(hResult)
    End If
    If LenB(sDescription) = 0 Then
        sDescription = "Error &H" & Hex$(hResult)
    End If
    On Error GoTo 0
    Err.Raise hResult, , sDescription
End Sub
