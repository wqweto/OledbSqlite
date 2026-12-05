VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cSqliteDb"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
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
Private Const STR_MODULE_NAME As String = "cSqliteDb"

'=========================================================================
' Methods
'=========================================================================

Public Function OpenConnection( _
            sFileName As String, _
            Optional ByVal CacheSizeMB As Long = 100, _
            Optional ByVal TempCacheSizeMB As Long = 20, _
            Optional TempDirectory As String, _
            Optional ByVal RowCacheRows As Long = 1000, _
            Optional ByVal ReadOnly As Boolean, _
            Optional ByVal BusyTimeoutMs As Long = 5000, _
            Optional ByVal TextColumnSize As Long) As ADODB.Connection
    Const FUNC_NAME     As String = "OpenConnection"
    Dim oDataSource     As cOsqDataSource
    Dim hResult         As Long
    Dim lDsoPtr         As LongPtr
    Dim uIid            As VBGUID
    Dim lSessionPtr     As LongPtr
    Dim oConn           As ADODB.Connection
    Dim pConstruct      As IADOConnectionConstruction15
    Dim vErr            As Variant

    On Error GoTo EH
    TraceLog "OpenConnection " & sFileName
    Set oDataSource = New cOsqDataSource
    With oDataSource.frProps
        .frValue(ucsPsDbInit, DBPROP_INIT_DATASOURCE) = sFileName
        .frValue(ucsPsDbInit, DBPROP_INIT_MODE) = IIf(ReadOnly, DB_MODE_READ, DB_MODE_READWRITE)
        .frValue(ucsPsDbInit, DBPROP_INIT_PROVIDERSTRING) = "CacheSizeMB=" & CacheSizeMB & ";TempCacheSizeMB=" & TempCacheSizeMB & _
            ";TempDirectory=" & TempDirectory & ";RowCacheRows=" & RowCacheRows & ";BusyTimeoutMs=" & BusyTimeoutMs & _
            ";TextColumnSize=" & TextColumnSize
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
    Set OpenConnection = oConn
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
