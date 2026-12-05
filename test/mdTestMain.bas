Attribute VB_Name = "mdTestMain"
'=========================================================================
'
' OledbSqlite tests
' Entry point: OledbSqliteTest.exe [/trace]
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "mdTestMain"

'=========================================================================
' Functions
'=========================================================================

Public Sub Main()
    Const FUNC_NAME     As String = "Main"
    Dim sTraceFile      As String

    On Error GoTo EH
    TestInit App.Path & "\testrun.log"
    If InStr(1, Command$, "/trace", vbTextCompare) > 0 Then
        sTraceFile = App.Path & "\trace.log"
        If LenB(Dir$(sTraceFile)) <> 0 Then
            Kill sTraceFile
        End If
        cSqliteDb.StartTrace sTraceFile
    End If
    TestSpike
    TestFinish
    Exit Sub
EH:
    TestError FUNC_NAME
    TestFinish
End Sub

Private Sub TestSpike()
    Const FUNC_NAME     As String = "TestSpike"
    Dim sFile           As String
    Dim hDb             As LongPtr
    Dim cn              As ADODB.Connection
    Dim rs              As ADODB.Recordset

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = App.Path & "\spike.db"
    pvDeleteFile sFile
    hDb = SqliteOpen(sFile, False)
    SqliteExec hDb, "CREATE TABLE t (id INTEGER PRIMARY KEY, name VARCHAR(50), amount MONEY, created DATE);" & _
        "INSERT INTO t (name, amount, created) VALUES ('one', 1.5, '2026-11-01'), ('two', 2.25, '2026-11-02'), ('three', NULL, NULL)"
    SqliteClose hDb
    TraceLog "=== OpenConnection"
    Set cn = cSqliteDb.OpenConnection(sFile)
    AssertEqual adStateOpen, cn.State, "cn.State"
    TestLog "  Provider=" & pvSafeEval(cn, "Provider")
    TestLog "  ConnectionString=" & pvSafeEval(cn, "ConnectionString")
    TestLog "  Version=" & cn.Version
    TraceLog "=== Properties"
    pvDumpProperties cn.Properties
    TraceLog "=== BeginTrans"
    pvTry cn, "BeginTrans"
    TraceLog "=== RollbackTrans"
    pvTry cn, "RollbackTrans"
    TraceLog "=== Recordset adCmdTableDirect, server-side keyset"
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseServer
    On Error Resume Next
    rs.Open "t", cn, adOpenKeyset, adLockReadOnly, adCmdTableDirect
    If Err.Number <> 0 Then
        TestLog "  rs.Open: &H" & Hex$(Err.Number) & " " & Err.Description
    End If
    On Error GoTo EH
    TraceLog "=== Execute"
    On Error Resume Next
    cn.Execute "UPDATE t SET name = name"
    If Err.Number <> 0 Then
        TestLog "  cn.Execute: &H" & Hex$(Err.Number) & " " & Err.Description
    End If
    On Error GoTo EH
    TraceLog "=== Close"
    Set rs = Nothing
    cn.Close
    Set cn = Nothing
    TraceLog "=== Done"
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Function pvSafeEval(oObj As Object, sName As String) As String
    On Error GoTo EH
    pvSafeEval = CallByName(oObj, sName, VbGet)
    Exit Function
EH:
    pvSafeEval = "<error &H" & Hex$(Err.Number) & " " & Err.Description & ">"
End Function

Private Sub pvTry(oObj As Object, sName As String)
    On Error GoTo EH
    CallByName oObj, sName, VbMethod
    TestLog "  " & sName & ": ok"
    Exit Sub
EH:
    TestLog "  " & sName & ": error &H" & Hex$(Err.Number) & " " & Err.Description
End Sub

Private Sub pvDumpProperties(oProps As ADODB.Properties)
    Dim oProp           As ADODB.Property

    For Each oProp In oProps
        TestLog "    " & oProp.Name & " = " & pvGetPropValue(oProp)
    Next
End Sub

Private Function pvGetPropValue(oProp As ADODB.Property) As String
    On Error GoTo EH
    pvGetPropValue = oProp.Value & vbNullString
    Exit Function
EH:
    pvGetPropValue = "<error &H" & Hex$(Err.Number) & ">"
End Function

Private Sub pvDeleteFile(sFile As String)
    If LenB(Dir$(sFile)) <> 0 Then
        Kill sFile
    End If
End Sub
