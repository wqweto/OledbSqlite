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
' Constants and member variables
'=========================================================================

Private Enum UcsTestTransOp
    ucsTrnBegin
    ucsTrnCommit
    ucsTrnRollback
End Enum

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
    TestConnection
    TestExecute
    TestParameters
    TestErrors
    TestTransactions
    TestReadOnly
    TestBadPath
    TestFinish
    Exit Sub
EH:
    TestError FUNC_NAME
    TestFinish
End Sub

Private Sub TestConnection()
    Const FUNC_NAME     As String = "TestConnection"
    Dim sFile           As String
    Dim cn              As ADODB.Connection

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("connection")
    TraceLog "=== " & FUNC_NAME
    Set cn = cSqliteDb.OpenConnection(sFile)
    AssertEqual adStateOpen, cn.State, "cn.State"
    AssertEqual "SQLite", cn.Properties("DBMS Name").Value, "DBMS Name"
    AssertTrue cn.Properties("DBMS Version").Value Like "3.*", "DBMS Version " & cn.Properties("DBMS Version").Value
    AssertEqual sFile, cn.Properties("Data Source Name").Value, "Data Source Name"
    cn.Close
    AssertEqual adStateClosed, cn.State, "cn.State after Close"
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Sub TestExecute()
    Const FUNC_NAME     As String = "TestExecute"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim vAffected       As Variant

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("execute")
    TraceLog "=== " & FUNC_NAME
    Set cn = cSqliteDb.OpenConnection(sFile)
    cn.Execute "CREATE TABLE t (id INTEGER PRIMARY KEY, name TEXT, amount REAL)", vAffected, adExecuteNoRecords
    AssertEqual 0, vAffected, "CREATE TABLE affected"
    cn.Execute "INSERT INTO t (name, amount) VALUES ('one', 1), ('two', 2), ('three', 3)", vAffected
    AssertEqual 3, vAffected, "INSERT affected"
    cn.Execute "UPDATE t SET amount = amount * 10 WHERE id >= 2", vAffected, adCmdText + adExecuteNoRecords
    AssertEqual 2, vAffected, "UPDATE affected"
    cn.Execute "UPDATE t SET name = upper(name); ; DELETE FROM t WHERE id = 1; -- trailing comment", vAffected
    AssertEqual 4, vAffected, "multi-statement affected"
    cn.Execute "SELECT count(*) FROM t", vAffected, adExecuteNoRecords
    cn.Close
    AssertEqual "2|THREE|50.0", pvQueryDb(sFile, "SELECT count(*) || '|' || min(name) || '|' || sum(amount) FROM t"), "table content"
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Sub TestParameters()
    Const FUNC_NAME     As String = "TestParameters"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim sText           As String
    Dim cmd             As ADODB.Command
    Dim vAffected       As Variant

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("params")
    TraceLog "=== " & FUNC_NAME
    Set cn = cSqliteDb.OpenConnection(sFile)
    cn.Execute "CREATE TABLE p (i, s, d, r, c, n, b, w, x)", , adExecuteNoRecords
    sText = "caf" & ChrW$(&HE9) & " " & ChrW$(&H416) & ChrW$(&H43E)
    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = cn
    cmd.CommandText = "INSERT INTO p (i, s, d, r, c, n, b, w, x) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)"
    cmd.Parameters.Append cmd.CreateParameter("i", adInteger, adParamInput, , 42)
    cmd.Parameters.Append cmd.CreateParameter("s", adVarWChar, adParamInput, 50, sText)
    cmd.Parameters.Append cmd.CreateParameter("d", adDate, adParamInput, , DateSerial(2026, 11, 28) + TimeSerial(13, 45, 10))
    cmd.Parameters.Append cmd.CreateParameter("r", adDouble, adParamInput, , 3.25)
    cmd.Parameters.Append cmd.CreateParameter("c", adCurrency, adParamInput, , CCur(1234.5678))
    cmd.Parameters.Append cmd.CreateParameter("n", adInteger, adParamInput, , Null)
    cmd.Parameters.Append cmd.CreateParameter("b", adBigInt, adParamInput, , CDec("9007199254740993"))
    cmd.Parameters.Append cmd.CreateParameter("w", adBoolean, adParamInput, , True)
    cmd.Parameters.Append cmd.CreateParameter("x", adVarChar, adParamInput, 10, vbNullString)
    cmd.Execute vAffected, , adExecuteNoRecords
    AssertEqual 1, vAffected, "INSERT affected"
    '--- same command again with new values
    cmd.Parameters("i").Value = 43
    cmd.Parameters("s").Value = "second"
    cmd.Execute vAffected, , adExecuteNoRecords
    AssertEqual 1, vAffected, "second INSERT affected"
    '--- parameters derived by the provider
    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = cn
    cmd.CommandText = "UPDATE p SET r = ? WHERE i = ?"
    cmd.Parameters.Refresh
    AssertEqual 2, cmd.Parameters.Count, "Parameters.Refresh count"
    cmd.Parameters(0).Value = 7.5
    cmd.Parameters(1).Value = 43
    cmd.Execute vAffected, , adExecuteNoRecords
    AssertEqual 1, vAffected, "UPDATE affected"
    '--- values passed as an array without Parameters
    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = cn
    cmd.CommandText = "DELETE FROM p WHERE i = ? AND s = ?"
    cmd.Execute vAffected, Array(43, "second"), adExecuteNoRecords
    AssertEqual 1, vAffected, "DELETE affected"
    '--- named parameters appended in a different order than in the text
    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = cn
    cmd.NamedParameters = True
    cmd.CommandText = "UPDATE p SET r = @r WHERE i = @i"
    cmd.Parameters.Append cmd.CreateParameter("@i", adInteger, adParamInput, , 42)
    cmd.Parameters.Append cmd.CreateParameter("@r", adDouble, adParamInput, , 9.5)
    cmd.Execute vAffected, , adExecuteNoRecords
    AssertEqual 1, vAffected, "named UPDATE affected"
    cn.Close
    AssertEqual "integer|42", pvQueryDb(sFile, "SELECT typeof(i) || '|' || i FROM p"), "int"
    AssertEqual sText, pvQueryDb(sFile, "SELECT s FROM p"), "unicode string"
    AssertEqual "2026-11-28 13:45:10", pvQueryDb(sFile, "SELECT d FROM p"), "date"
    AssertEqual "real|9.5", pvQueryDb(sFile, "SELECT typeof(r) || '|' || r FROM p"), "double by name"
    AssertEqual "real|1234.5678", pvQueryDb(sFile, "SELECT typeof(c) || '|' || c FROM p"), "currency"
    AssertEqual "null", pvQueryDb(sFile, "SELECT typeof(n) FROM p"), "null"
    AssertEqual "integer|9007199254740993", pvQueryDb(sFile, "SELECT typeof(b) || '|' || b FROM p"), "bigint"
    AssertEqual "integer|1", pvQueryDb(sFile, "SELECT typeof(w) || '|' || w FROM p"), "boolean"
    AssertEqual "text|0", pvQueryDb(sFile, "SELECT typeof(x) || '|' || length(x) FROM p"), "empty string"
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Sub TestErrors()
    Const FUNC_NAME     As String = "TestErrors"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim sError          As String

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("errors")
    TraceLog "=== " & FUNC_NAME
    Set cn = cSqliteDb.OpenConnection(sFile)
    cn.Execute "CREATE TABLE e (id INTEGER PRIMARY KEY, name TEXT NOT NULL UNIQUE)", , adExecuteNoRecords
    sError = pvExecuteError(cn, "SELEC 1")
    AssertTrue InStr(sError, "syntax error") > 0, "syntax error: " & sError
    sError = pvExecuteError(cn, "INSERT INTO missing VALUES (1)")
    AssertTrue InStr(sError, "no such table") > 0, "missing table: " & sError
    cn.Execute "INSERT INTO e (name) VALUES ('a')", , adExecuteNoRecords
    sError = pvExecuteError(cn, "INSERT INTO e (name) VALUES ('a')")
    AssertTrue InStr(sError, "UNIQUE") > 0, "unique violation: " & sError
    sError = pvExecuteError(cn, "INSERT INTO e (name) VALUES (NULL)")
    AssertTrue InStr(sError, "NOT NULL") > 0, "not null violation: " & sError
    '--- connection stays usable after errors
    cn.Execute "INSERT INTO e (name) VALUES ('b')", , adExecuteNoRecords
    cn.Close
    AssertEqual "2", pvQueryDb(sFile, "SELECT count(*) FROM e"), "rows after errors"
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Sub TestTransactions()
    Const FUNC_NAME     As String = "TestTransactions"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim sError          As String

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("trans")
    TraceLog "=== " & FUNC_NAME
    Set cn = cSqliteDb.OpenConnection(sFile)
    cn.Execute "CREATE TABLE x (v INTEGER)", , adExecuteNoRecords
    cn.BeginTrans
    cn.Execute "INSERT INTO x VALUES (1)", , adExecuteNoRecords
    cn.RollbackTrans
    AssertEqual "0", pvQueryDb(sFile, "SELECT count(*) FROM x"), "count after rollback"
    cn.BeginTrans
    cn.Execute "INSERT INTO x VALUES (2)", , adExecuteNoRecords
    cn.Execute "INSERT INTO x VALUES (3)", , adExecuteNoRecords
    cn.CommitTrans
    AssertEqual "2", pvQueryDb(sFile, "SELECT count(*) FROM x"), "count after commit"
    cn.BeginTrans
    sError = pvTransError(cn, ucsTrnBegin)
    AssertTrue LenB(sError) <> 0, "nested BeginTrans fails: " & sError
    cn.RollbackTrans
    '--- no transaction open
    sError = pvTransError(cn, ucsTrnCommit)
    AssertTrue LenB(sError) <> 0, "CommitTrans without BeginTrans fails: " & sError
    sError = pvTransError(cn, ucsTrnRollback)
    AssertTrue LenB(sError) <> 0, "RollbackTrans without BeginTrans fails: " & sError
    cn.Execute "INSERT INTO x VALUES (4)", , adExecuteNoRecords
    '--- open transaction is rolled back when the connection is released
    cn.BeginTrans
    cn.Execute "INSERT INTO x VALUES (5)", , adExecuteNoRecords
    Set cn = Nothing
    AssertEqual "2,3,4", pvQueryDb(sFile, "SELECT group_concat(v) FROM (SELECT v FROM x ORDER BY v)"), "values after close"
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Sub TestReadOnly()
    Const FUNC_NAME     As String = "TestReadOnly"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim sError          As String

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("readonly", "CREATE TABLE r (v INTEGER); INSERT INTO r VALUES (1)")
    TraceLog "=== " & FUNC_NAME
    Set cn = cSqliteDb.OpenConnection(sFile, ReadOnly:=True)
    AssertEqual True, cn.Properties("Read-Only Data Source").Value, "Read-Only Data Source"
    sError = pvExecuteError(cn, "UPDATE r SET v = 2")
    AssertTrue InStr(sError, "readonly") > 0, "UPDATE on read-only: " & sError
    cn.Close
    AssertEqual "1", pvQueryDb(sFile, "SELECT v FROM r"), "value unchanged"
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Sub TestBadPath()
    Const FUNC_NAME     As String = "TestBadPath"
    Dim sError          As String

    On Error GoTo EH
    TestBegin FUNC_NAME
    TraceLog "=== " & FUNC_NAME
    sError = pvOpenError(App.Path & "\missing-folder\x.db", ReadOnly:=False)
    AssertTrue LenB(sError) <> 0, "missing folder: " & sError
    sError = pvOpenError(App.Path & "\missing.db", ReadOnly:=True)
    AssertTrue LenB(sError) <> 0, "missing file read-only: " & sError
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Function pvCreateDb(sName As String, Optional Sql As String) As String
    Dim hDb             As LongPtr

    pvCreateDb = App.Path & "\test_" & sName & ".db"
    pvDeleteFile pvCreateDb
    If LenB(Sql) <> 0 Then
        hDb = SqliteOpen(pvCreateDb, False)
        SqliteExec hDb, Sql
        SqliteClose hDb
    End If
End Function

Private Function pvQueryDb(sFile As String, sSql As String) As String
    Const FUNC_NAME     As String = "pvQueryDb"
    Dim hDb             As LongPtr

    On Error GoTo EH
    hDb = SqliteOpen(sFile, True)
    pvQueryDb = SqliteQueryValue(hDb, sSql) & vbNullString
    SqliteClose hDb
    Exit Function
EH:
    pvQueryDb = "<error &H" & Hex$(Err.Number) & " " & Err.Description & ">"
    SqliteClose hDb
End Function

Private Function pvExecuteError(cn As ADODB.Connection, sSql As String) As String
    On Error GoTo EH
    cn.Execute sSql, , adExecuteNoRecords
    Exit Function
EH:
    pvExecuteError = "&H" & Hex$(Err.Number) & " " & Err.Description
    TestLog "  expected error: " & pvExecuteError
End Function

Private Function pvTransError(cn As ADODB.Connection, ByVal eOp As UcsTestTransOp) As String
    On Error GoTo EH
    Select Case eOp
    Case ucsTrnBegin
        cn.BeginTrans
    Case ucsTrnCommit
        cn.CommitTrans
    Case ucsTrnRollback
        cn.RollbackTrans
    End Select
    Exit Function
EH:
    pvTransError = "&H" & Hex$(Err.Number) & " " & Err.Description
    TestLog "  expected error: " & pvTransError
End Function

Private Function pvOpenError(sFile As String, ByVal ReadOnly As Boolean) As String
    Dim cn              As ADODB.Connection

    On Error GoTo EH
    Set cn = cSqliteDb.OpenConnection(sFile, ReadOnly:=ReadOnly)
    cn.Close
    Exit Function
EH:
    pvOpenError = "&H" & Hex$(Err.Number) & " " & Err.Description
    TestLog "  expected error: " & pvOpenError
End Function

Private Sub pvDeleteFile(sFile As String)
    If LenB(Dir$(sFile)) <> 0 Then
        Kill sFile
    End If
End Sub
