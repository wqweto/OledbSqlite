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
' sConnStr is a list of Key=Value pairs separated by ;
' (keys are case-insensitive, values may be quoted with "" or ''):
'
'   Data Source     -- database file name, required (aliases Database, DataSource,
'                      Filename)
'   Mode            -- Read (or ReadOnly) opens the file read-only, anything else
'                      opens it read/write (default)
'   CacheSizeMB     -- page cache of the main database in MB (default 100)
'   TempCacheSizeMB -- page cache of the temp database in MB (default 20), used
'                      by sorting and by snapshots of views/WITHOUT ROWID tables
'   TempDirectory   -- folder for SQLite temp files (default system temp folder)
'   RowCacheRows    -- rows cached by server-side cursors (default 1000, in
'                      blocks of 100, at least 2 blocks)
'   BusyTimeoutMs   -- wait time in ms on a locked database (default 5000)
'   TextColumnSize  -- size of TEXT columns without CHAR(n) (default 0 i.e.
'                      reported as long text/memo fields)
'
' Example: Data Source="C:\Data\test.db";Mode=Read;CacheSizeMB=200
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
    sFileName = pvGetOption(sConnStr, "data source|datasource|database|filename")
    If LenB(sFileName) = 0 Then
        On Error GoTo 0
        Err.Raise E_INVALIDARG, , "Data Source missing in the connection string"
    End If
    sMode = LCase$(pvGetOption(sConnStr, "mode"))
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
    lDsoPtr = 0
    lSessionPtr = 0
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

'--- value of the first key=value pair whose key is one of the |-separated sKeys (lower case), empty when missing
Private Function pvGetOption(sConnStr As String, sKeys As String) As String
    Dim lPos            As Long
    Dim lEnd            As Long
    Dim sKey            As String
    Dim sQuote          As String
    Dim sValue          As String

    lPos = 1
    Do While lPos <= Len(sConnStr)
        lEnd = InStr(lPos, sConnStr, "=")
        If lEnd = 0 Then
            Exit Do
        End If
        sKey = LCase$(Trim$(Mid$(sConnStr, lPos, lEnd - lPos)))
        lPos = lEnd + 1
        Do While Mid$(sConnStr, lPos, 1) = " "
            lPos = lPos + 1
        Loop
        sQuote = Mid$(sConnStr, lPos, 1)
        If sQuote = """" Or sQuote = "'" Then
            lEnd = InStr(lPos + 1, sConnStr, sQuote)
            If lEnd = 0 Then
                lEnd = Len(sConnStr) + 1
            End If
            sValue = Mid$(sConnStr, lPos + 1, lEnd - lPos - 1)
            lEnd = InStr(lEnd, sConnStr, ";")
        Else
            lEnd = InStr(lPos, sConnStr, ";")
            If lEnd = 0 Then
                sValue = Trim$(Mid$(sConnStr, lPos))
            Else
                sValue = Trim$(Mid$(sConnStr, lPos, lEnd - lPos))
            End If
        End If
        If InStr("|" & sKeys & "|", "|" & sKey & "|") > 0 Then
            pvGetOption = sValue
            Exit Function
        End If
        If lEnd = 0 Then
            Exit Do
        End If
        '--- empty pairs (;;) are skipped
        lPos = lEnd + 1
        Do While Mid$(sConnStr, lPos, 1) = ";" Or Mid$(sConnStr, lPos, 1) = " "
            lPos = lPos + 1
        Loop
    Loop
End Function
