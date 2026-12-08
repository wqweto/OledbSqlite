VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cConnection"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'=========================================================================
'
' OledbSqlite RC6 replacement
' RC6's cConnection over an ADODB.Connection of OledbSqlite, opened with
' RC6 Compat=True so the SQL behaves as in RC6. BeginTrans nests with a
' counter, only the outermost commits. A template with the members one
' application used, see README.md
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "cConnection"

'=========================================================================
' Public events
'=========================================================================

Event CommitTransComplete()
Event RollbackTransComplete()
Event CommitForSavePointComplete(SavePointName As String)
Event SavePointReleased(SavePointName As String)
Event RollbackToSavePointComplete(SavePointName As String)

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_PROGID_PROVIDER       As String = "OledbSqlite.Provider"
Private Const STR_CONN_STRING           As String = "Data Source=""%1"";Mode=%2;RC6 Compat=True;Command Timeout=0"
Private Const STR_MODE_OPEN             As String = "ReadWrite"
Private Const STR_MODE_CREATE           As String = "ReadWriteCreate"
Private Const STR_ENV_TRACE             As String = "OLEDBSQLITE_TRACE"

Private m_oConn                     As ADODB.Connection
Private m_lTransLevel               As Long
Private m_bMapDbNullToEmpty         As Boolean

'=========================================================================
' Error management
'=========================================================================

Private Sub RaiseError(sFunction As String)
    PopRaiseError PushError, STR_MODULE_NAME, sFunction
End Sub

'=========================================================================
' Properties
'=========================================================================

Property Let BusyTimeOutSeconds(ByVal dblValue As Double)
    Const FUNC_NAME     As String = "BusyTimeOutSeconds [let]"

    On Error GoTo EH
    pvExecute "PRAGMA busy_timeout=" & CLng(dblValue * 1000)
    Exit Property
EH:
    RaiseError FUNC_NAME
End Property

Property Get TotalAffectedRowsInSession() As Long
    Const FUNC_NAME     As String = "TotalAffectedRowsInSession [get]"
    Dim oRs             As ADODB.Recordset

    On Error GoTo EH
    Set oRs = m_oConn.Execute("SELECT total_changes()", , adCmdText)
    TotalAffectedRowsInSession = oRs.Fields(0).Value
    oRs.Close
    Exit Property
EH:
    RaiseError FUNC_NAME
End Property

Property Get MapDbNullToEmpty() As Boolean
    MapDbNullToEmpty = m_bMapDbNullToEmpty
End Property

Property Let MapDbNullToEmpty(ByVal bValue As Boolean)
    m_bMapDbNullToEmpty = bValue
End Property

'=========================================================================
' Methods
'=========================================================================

Public Function OpenDB(sFileName As String) As Boolean
    Const FUNC_NAME     As String = "OpenDB"

    On Error GoTo EH
    pvOpen sFileName, STR_MODE_OPEN
    '--- success
    OpenDB = True
    Exit Function
EH:
    RaiseError FUNC_NAME
End Function

Public Function CreateNewDB(sFileName As String) As Boolean
    Const FUNC_NAME     As String = "CreateNewDB"

    On Error GoTo EH
    pvOpen sFileName, STR_MODE_CREATE
    '--- success
    CreateNewDB = True
    Exit Function
EH:
    RaiseError FUNC_NAME
End Function

Public Function Execute(sSql As String) As Boolean
    Const FUNC_NAME     As String = "Execute"

    On Error GoTo EH
    pvExecute sSql
    '--- success
    Execute = True
    Exit Function
EH:
    RaiseError FUNC_NAME
End Function

Public Function OpenRecordset(sSql As String, Optional ByVal ReadOnly As Boolean) As cRecordset
    Const FUNC_NAME     As String = "OpenRecordset"
    Dim oRs             As cRecordset

    On Error GoTo EH
    Set oRs = New cRecordset
    oRs.OpenRecordset sSql, Me, ReadOnly:=ReadOnly
    Set OpenRecordset = oRs
    Exit Function
EH:
    RaiseError FUNC_NAME
End Function

Public Function CreateCommand(sSql As String) As cCommand
    Const FUNC_NAME     As String = "CreateCommand"
    Dim oCmd            As cCommand

    On Error GoTo EH
    Set oCmd = New cCommand
    oCmd.frInit m_oConn, sSql
    Set CreateCommand = oCmd
    Exit Function
EH:
    RaiseError FUNC_NAME
End Function

Public Sub BeginTrans()
    Const FUNC_NAME     As String = "BeginTrans"

    On Error GoTo EH
    If m_lTransLevel = 0 Then
        pvExecute "BEGIN IMMEDIATE"
    End If
    m_lTransLevel = m_lTransLevel + 1
    Exit Sub
EH:
    RaiseError FUNC_NAME
End Sub

Public Sub CommitTrans()
    Const FUNC_NAME     As String = "CommitTrans"

    On Error GoTo EH
    If m_lTransLevel = 1 Then
        pvExecute "COMMIT"
        m_lTransLevel = 0
        RaiseEvent CommitTransComplete
    ElseIf m_lTransLevel > 1 Then
        m_lTransLevel = m_lTransLevel - 1
    End If
    Exit Sub
EH:
    RaiseError FUNC_NAME
End Sub

Public Sub RollbackTrans()
    Const FUNC_NAME     As String = "RollbackTrans"

    On Error GoTo EH
    If m_lTransLevel > 0 Then
        m_lTransLevel = 0
        pvExecute "ROLLBACK"
        RaiseEvent RollbackTransComplete
    End If
    Exit Sub
EH:
    RaiseError FUNC_NAME
End Sub

Public Sub CompactDataBase()
    Const FUNC_NAME     As String = "CompactDataBase"

    On Error GoTo EH
    pvExecute "VACUUM"
    Exit Sub
EH:
    RaiseError FUNC_NAME
End Sub

Public Sub Cancel()
    Const FUNC_NAME     As String = "Cancel"

    On Error GoTo EH
    If Not m_oConn Is Nothing Then
        m_oConn.Cancel
    End If
    Exit Sub
EH:
    RaiseError FUNC_NAME
End Sub

Public Function GetDateString(ByVal dDate As Date) As String
    GetDateString = Format$(dDate, "yyyy\-mm\-dd hh\:nn\:ss")
End Function

Public Function LastDBError() As String
    If Not m_oConn Is Nothing Then
        If m_oConn.Errors.Count > 0 Then
            LastDBError = m_oConn.Errors(0).Description
        End If
    End If
End Function

Friend Function frOpenAdoRecordset(sSql As String, ByVal bReadOnly As Boolean) As ADODB.Recordset
    Const FUNC_NAME     As String = "frOpenAdoRecordset"
    Dim oRs             As ADODB.Recordset

    On Error GoTo EH
    Set oRs = New ADODB.Recordset
    oRs.CursorLocation = adUseClient
    oRs.Open sSql, m_oConn, adOpenStatic, IIf(bReadOnly, adLockReadOnly, adLockBatchOptimistic), adCmdText
    Set oRs.ActiveConnection = Nothing
    Set frOpenAdoRecordset = oRs
    Exit Function
EH:
    RaiseError FUNC_NAME
End Function

Private Sub pvOpen(sFileName As String, sMode As String)
    Dim oProvider       As Object
    Dim sTraceFile      As String

    Set oProvider = CreateObject(STR_PROGID_PROVIDER)
    '--- the environment variable names a file for a trace of every OLE DB call
    sTraceFile = Environ$(STR_ENV_TRACE)
    If LenB(sTraceFile) <> 0 Then
        oProvider.SqliteStartTrace sTraceFile
    End If
    Set m_oConn = oProvider.SqliteOpenConnection(Printf(STR_CONN_STRING, sFileName, sMode))
    m_lTransLevel = 0
End Sub

Private Sub pvExecute(sSql As String)
    m_oConn.Execute sSql, , adCmdText Or adExecuteNoRecords
End Sub

'=========================================================================
' Base class events
'=========================================================================

Private Sub Class_Initialize()
    m_bMapDbNullToEmpty = True
End Sub
