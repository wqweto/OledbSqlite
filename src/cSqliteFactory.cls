VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cSqliteFactory"
Attribute VB_GlobalNameSpace = True
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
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
' references without AddRef, so they are not released here. StartTrace
' logs every OLE DB call to a file. The class is GlobalMultiUse, i.e. the
' methods are called directly.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "cSqliteFactory"

'=========================================================================
' Methods
'=========================================================================

'=========================================================================
' SqliteOpenConnection
'
' sConnStr is a list of Key=Value pairs separated by ; as in OLE DB init strings:
' keys are case-insensitive, the last of repeated keys wins, values may be quoted
' with "" or '' (needed for ; or leading/trailing spaces) and a doubled quote
' inside a quoted value is a literal one i.e. Data Source='C:\It''s\x.db'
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
'   Mode            -- Read (or ReadOnly) opens the file read-only, anything else
'                      opens it read/write (default)
'   CacheSizeMB     -- page cache of the main database in MB (default 100), the
'                      temp database (snapshots) gets another 20% of it
'   TempDirectory   -- folder for SQLite temp files (default system temp folder)
'   RowCacheRows    -- rows cached by server-side cursors (default 1000, in
'                      blocks of 100, at least 2 blocks)
'   BusyTimeoutMs   -- wait time in ms on a locked database (default 5000)
'   TextColumnSize  -- size of TEXT columns without CHAR(n) (default 0 i.e.
'                      reported as long text/memo fields)
'   JournalMode     -- PRAGMA journal_mode set on read/write connections i.e. WAL,
'                      DELETE, TRUNCATE, PERSIST, MEMORY or OFF (default none i.e.
'                      the file keeps its mode, WAL stays set in the file)
'   RC6Compat       -- True adds the collations and SQL functions of RC6's
'                      cConnection (NOCASE, Latin, lower, like, round, the VB
'                      functions etc.) for databases RC6 made, untyped columns
'                      typed by their first value (adVariant without one) and
'                      all columns writable, not with hDB
'
' Example: Data Source="C:\Data\test.db";Mode=Read;CacheSizeMB=200
'          hDB=12345678 (shares cn.Properties("Database Handle").Value of a cn)
'
'=========================================================================
Public Function SqliteOpenConnection(sConnStr As String) As ADODB.Connection
    Const FUNC_NAME     As String = "SqliteOpenConnection"
    Dim sFileName       As String
    Dim sMode           As String
    Dim oDataSource     As cOsqDataSource
    Dim hResult         As Long
    Dim lDsoPtr         As LongPtr
    Dim uIid            As VBGUID
    Dim lSessionPtr     As LongPtr
    Dim oConn           As ADODB.Connection
    Dim pConstruct      As IADOConnectionConstruction15
    Dim vErr            As Variant

    TraceLog "SqliteOpenConnection " & sConnStr
    sFileName = GetConnStrOption(sConnStr, "data source|datasource|database|filename")
    If LenB(sFileName) = 0 And LenB(GetConnStrOption(sConnStr, "hdb|database handle")) = 0 Then
        On Error GoTo 0
        Err.Raise E_INVALIDARG, , "Data Source or hDB missing in the connection string"
    End If
    sMode = LCase$(GetConnStrOption(sConnStr, "mode"))
    On Error GoTo EH
    Set oDataSource = New cOsqDataSource
    With oDataSource.frProps
        .frValue(ucsPsDbInit, DBPROP_INIT_DATASOURCE) = sFileName
        .frValue(ucsPsDbInit, DBPROP_INIT_MODE) = IIf(sMode = "read" Or sMode = "readonly", DB_MODE_READ, DB_MODE_READWRITE)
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

Public Sub StartTrace(sFileName As String)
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

