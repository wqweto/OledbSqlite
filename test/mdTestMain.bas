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

Private Const STR_KEYSET_TABLE As String = "CREATE TABLE k (id INTEGER PRIMARY KEY, name VARCHAR(50), amount MONEY, created DATE, flag BIT, big BIGINT, note TEXT, data BLOB, r REAL);" & _
    "WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i + 1 FROM n WHERE i < 1050) " & _
    "INSERT INTO k SELECT i, 'name ' || i, i * 1.25, date('2026-01-01', '+' || i || ' days'), i % 2, i * 4294967296, 'note ' || i, CAST(printf('%04d', i) AS BLOB), i / 4.0 FROM n;" & _
    "DELETE FROM k WHERE id % 100 = 0"
Private Const STR_UPDATE_TABLE As String = "CREATE TABLE u (id INTEGER PRIMARY KEY, name VARCHAR(50) NOT NULL UNIQUE, amount MONEY, created DATE, flag BIT DEFAULT 1, note TEXT);" & _
    "WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i + 1 FROM n WHERE i < 10) " & _
    "INSERT INTO u SELECT i, 'name ' || i, i * 1.5, NULL, 0, 'note ' || i FROM n"

Private Enum UcsTestTransOp
    ucsTrnBegin
    ucsTrnCommit
    ucsTrnRollback
End Enum

Private Type UcsProbeRow
    Value                       As Variant
    Text                        As String
End Type

'=========================================================================
' Functions
'=========================================================================

Public Sub Main()
    Const FUNC_NAME     As String = "Main"
    Dim aArgs()         As String
    Dim sTraceFile      As String
    Dim lCase           As Long

    On Error GoTo EH
    TestInit App.Path & "\testrun.log"
    aArgs = SplitArgs(Command$)
    If pvHasArg(aArgs, "trace") Then
        sTraceFile = App.Path & "\trace.log"
        If LenB(Dir$(sTraceFile)) <> 0 Then
            Kill sTraceFile
        End If
        SqliteStartTrace sTraceFile
    End If
    If pvHasArg(aArgs, "chapscan") Or LenB(pvGetArgValue(aArgs, "chapscan")) <> 0 Then
        TestChapterScan OnlyCase:=Val(pvGetArgValue(aArgs, "chapscan"))
        TestFinish
        Exit Sub
    End If
    lCase = Val(pvGetArgValue(aArgs, "memscan"))
    If lCase > 0 Then
        TestMemScan lCase, CacheSizeMB:=Val(pvGetArgValue(aArgs, "cachemb")), SqlDatabase:=pvGetArgValue(aArgs, "sqldb")
        TestFinish
        Exit Sub
    End If
    If pvHasArg(aArgs, "ftsbuild") Then
        TestFtsBuild
        TestFinish
        Exit Sub
    End If
    If pvHasArg(aArgs, "tracebench") Then
        TestTraceBench
        TestFinish
        Exit Sub
    End If

    If pvHasArg(aArgs, "namescan") Then
        TestNameScan
        TestFinish
        Exit Sub
    End If
    TestConnection
    TestExecute
    TestParameters
    TestErrors
    TestTransactions
    TestReadOnly
    TestBadPath
    TestConnStr
    TestKeyset
    TestForwardOnly
    TestUpdate
    TestViews
    TestClientSide
    TestExtras
    TestServerFilter
    TestFtsFilter
    TestFind
    TestChapterValues
    TestGuidColumns
    TestJournalMode
    TestPageSize
    TestDbHandle
    TestDropOnRelease
    TestRc6Compat
    TestDateTimeTypes
    TestRc6CompatColumns
    TestFieldProperties
    TestConnOptions
    TestEncryption
    TestProviderProgId
    TestAsAny
    If pvHasArg(aArgs, "perf") Then
        TestPerformance
        TestRealData
        TestChapterScan
    End If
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
    Set cn = pvOpenConnection(sFile)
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
    Set cn = pvOpenConnection(sFile)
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
    Set cn = pvOpenConnection(sFile)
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
    Set cn = pvOpenConnection(sFile)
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
    Set cn = pvOpenConnection(sFile)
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
    Set cn = pvOpenConnection(sFile, ReadOnly:=True)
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
    sError = pvOpenError("Data Source=" & App.Path & "\missing-folder\x.db")
    AssertTrue LenB(sError) <> 0, "missing folder: " & sError
    sError = pvOpenError("Mode=Read; Data Source='" & App.Path & "\missing.db'")
    AssertTrue LenB(sError) <> 0, "missing file read-only: " & sError
    sError = pvOpenError("Mode=Read;;CacheSizeMB=10")
    AssertTrue InStr(sError, "Data Source") > 0, "no Data Source: " & sError
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Sub TestConnStr()
    Const FUNC_NAME     As String = "TestConnStr"
    Dim sDir            As String
    Dim sFile           As String
    Dim sConnStr        As String
    Dim cn              As ADODB.Connection

    On Error GoTo EH
    TestBegin FUNC_NAME
    TraceLog "=== " & FUNC_NAME
    sDir = App.Path & "\it's;dir"
    If LenB(Dir$(sDir, vbDirectory)) = 0 Then
        MkDir sDir
    End If
    sFile = sDir & "\test_connstr.db"
    pvDeleteFile sFile
    '--- the last Data Source wins, '' and ; inside quotes, "" inside quotes must not end the value
    sConnStr = "Data Source=" & App.Path & "\missing-folder\x.db; data source = '" & Replace(sFile, "'", "''") & "' ;;" & _
        "Junk=""a"""";Data Source=bad"";CacheSizeMB='10';BusyTimeoutMs=;Mode=""ReadWriteCreate"""
    Set cn = SqliteOpenConnection(sConnStr)
    AssertEqual sFile, cn.Properties("Data Source").Value, "Data Source"
    AssertEqual -10240, cn.Execute("PRAGMA cache_size").Fields(0).Value, "cache_size"
    AssertEqual -2048, cn.Execute("PRAGMA temp.cache_size").Fields(0).Value, "temp.cache_size"
    cn.Execute "CREATE TABLE t (s TEXT)"
    cn.Close
    '--- double quotes, read-only
    Set cn = SqliteOpenConnection("Mode = 'Read' ; Data Source = """ & sFile & """")
    AssertEqual 0, cn.Execute("SELECT COUNT(*) FROM t").Fields(0).Value, "read-only count"
    AssertTrue LenB(pvExecuteError(cn, "INSERT INTO t VALUES ('x')")) <> 0, "read-only insert fails"
    cn.Close
    pvDeleteFile sFile
    RmDir sDir
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Sub TestKeyset()
    Const FUNC_NAME     As String = "TestKeyset"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim rs              As ADODB.Recordset
    Dim vBookmark       As Variant
    Dim lCount          As Long
    Dim dblSum          As Double
    Dim vBig            As Variant

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("keyset", STR_KEYSET_TABLE)
    TraceLog "=== " & FUNC_NAME
    Set cn = pvOpenConnection(sFile)
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseServer
    rs.Open "k", cn, adOpenKeyset, adLockReadOnly, adCmdTableDirect
    TraceLog "--- opened"
    TestLog "  CursorType=" & rs.CursorType & ", LockType=" & rs.LockType
    AssertTrue rs.Supports(adBookmark), "Supports(adBookmark)"
    AssertTrue rs.Supports(adMovePrevious), "Supports(adMovePrevious)"
    AssertTrue rs.Supports(adApproxPosition), "Supports(adApproxPosition)"
    TraceLog "--- RecordCount"
    AssertEqual 1040, rs.RecordCount, "RecordCount"
    TraceLog "--- RecordCount done"
    AssertEqual 9, rs.Fields.Count, "Fields.Count"
    pvAssertField rs.Fields("id"), adInteger, 4
    pvAssertField rs.Fields("name"), adVarWChar, 50
    pvAssertField rs.Fields("amount"), adCurrency, 8
    pvAssertField rs.Fields("created"), adDate, 8
    pvAssertField rs.Fields("flag"), adBoolean, 2
    pvAssertField rs.Fields("big"), adBigInt, 8
    pvAssertField rs.Fields("note"), adLongVarWChar, -1
    pvAssertField rs.Fields("data"), adLongVarBinary, -1
    pvAssertField rs.Fields("r"), adDouble, 8
    '--- first row values
    rs.MoveFirst
    AssertEqual 1, rs!id.Value, "first id"
    AssertEqual "name 1", rs!Name.Value, "first name"
    AssertEqual CCur(1.25), rs!amount.Value, "first amount"
    AssertEqual DateSerial(2026, 1, 2), rs!created.Value, "first created"
    AssertEqual True, rs!flag.Value, "first flag"
    AssertEqual "note 1", rs!note.Value, "first note"
    AssertEqual "0001", StrConv(rs!Data.Value, vbUnicode), "first data"
    AssertEqual 0.25, rs!r.Value, "first r"
    vBig = rs!big.Value
    TestLog "  big VarType=" & VarType(vBig) & " Value=" & vBig
    AssertEqual "4294967296", CStr(vBig), "first big"
    '--- navigation
    rs.MoveLast
    AssertEqual 1050, rs!id.Value, "last id"
    rs.MovePrevious
    AssertEqual 1049, rs!id.Value, "previous id"
    AssertEqual 1039, rs.AbsolutePosition, "AbsolutePosition"
    TraceLog "--- AbsolutePosition"
    rs.AbsolutePosition = 500
    TraceLog "--- AbsolutePosition done"
    AssertEqual 505, rs!id.Value, "id at AbsolutePosition 500"
    rs.Move 10
    AssertEqual 515, rs!id.Value, "id after Move 10"
    '--- bookmarks round trip like GridEx
    vBookmark = rs.Bookmark
    rs.MoveFirst
    rs.Bookmark = vBookmark
    AssertEqual 515, rs!id.Value, "id at bookmark"
    AssertTrue rs.Bookmark = vBookmark, "bookmark reads back equal"
    AssertEqual adCompareLessThan, rs.CompareBookmarks(vBookmark, pvBookmarkOf(rs, 601)), "CompareBookmarks"
    '--- full scan in blocks of 100 like GridEx
    rs.CacheSize = 100
    rs.MoveFirst
    Do While Not rs.EOF
        lCount = lCount + 1
        dblSum = dblSum + rs!id.Value
        rs.MoveNext
    Loop
    rs.CacheSize = 1
    AssertEqual 1040, lCount, "rows scanned"
    AssertEqual 546275#, dblSum, "sum of ids"
    '--- backwards scan
    lCount = 0
    rs.MoveLast
    Do While Not rs.BOF
        lCount = lCount + 1
        rs.MovePrevious
    Loop
    AssertEqual 1040, lCount, "rows scanned backwards"
    rs.Close
    '--- row deleted by another connection after the keyset was built
    rs.Open "k", cn, adOpenKeyset, adLockReadOnly, adCmdTableDirect
    pvExecuteRaw sFile, "DELETE FROM k WHERE id = 555"
    rs.AbsolutePosition = 549
    AssertEqual 554, pvTryFieldValue(rs, "id") + 0, "row before the deleted one"
    rs.MoveNext
    TestLog "  deleted row: " & pvTryFieldValue(rs, "id")
    AssertTrue pvTryFieldValue(rs, "id") Like "<error*", "deleted row reports an error"
    rs.MoveNext
    AssertEqual 556, pvTryFieldValue(rs, "id") + 0, "row after the deleted one"
    rs.Close
    cn.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Sub TestForwardOnly()
    Const FUNC_NAME     As String = "TestForwardOnly"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim rs              As ADODB.Recordset
    Dim lCount          As Long
    Dim cmd             As ADODB.Command

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("forward", STR_KEYSET_TABLE)
    TraceLog "=== " & FUNC_NAME
    Set cn = pvOpenConnection(sFile)
    '--- cn.Execute returning rows
    Set rs = cn.Execute("SELECT count(*) AS cnt, sum(id) FROM k")
    AssertEqual 1040, rs!cnt.Value, "count(*)"
    AssertEqual 546275, rs.Fields(1).Value, "sum(id)"
    rs.Close
    '--- untyped expression columns
    Set rs = cn.Execute("SELECT 1 + 1 AS two, 'x' || 'y' AS s, 2.5 AS d, NULL AS n")
    pvAssertField rs!two, adBigInt, 8
    pvAssertField rs!d, adDouble, 8
    AssertEqual 2, rs!two.Value, "two"
    AssertEqual "xy", rs!s.Value, "s"
    AssertEqual 2.5, rs!d.Value, "d"
    AssertTrue IsNull(rs!n.Value), "n is Null"
    rs.Close
    '--- empty result
    Set rs = cn.Execute("SELECT * FROM k WHERE id < 0")
    AssertTrue rs.EOF, "empty result EOF"
    AssertEqual 9, rs.Fields.Count, "empty result Fields.Count"
    rs.Close
    '--- rs.Open with SQL, keyset asked for and a static snapshot returned
    Set rs = New ADODB.Recordset
    rs.Open "SELECT id, name FROM k WHERE id <= 20 ORDER BY id DESC", cn, adOpenKeyset, adLockReadOnly, adCmdText
    AssertEqual adOpenStatic, rs.CursorType, "SQL CursorType"
    lCount = 0
    Do While Not rs.EOF
        lCount = lCount + 1
        rs.MoveNext
    Loop
    AssertEqual 20, lCount, "rows of SQL recordset"
    rs.MoveFirst
    AssertEqual 20, rs!id.Value, "MoveFirst on SQL recordset"
    rs.Close
    '--- parameterized query
    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = cn
    cmd.CommandText = "SELECT name FROM k WHERE id = ?"
    cmd.Parameters.Append cmd.CreateParameter("id", adInteger, adParamInput, , 77)
    Set rs = cmd.Execute
    AssertEqual "name 77", rs!Name.Value, "parameterized SELECT"
    rs.Close
    '--- table direct forward-only streams the table
    Set rs = New ADODB.Recordset
    rs.Open "k", cn, adOpenForwardOnly, adLockReadOnly, adCmdTableDirect
    lCount = 0
    Do While Not rs.EOF
        lCount = lCount + 1
        rs.MoveNext
    Loop
    AssertEqual 1040, lCount, "rows of forward-only table"
    rs.Close
    cn.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Sub TestUpdate()
    Const FUNC_NAME     As String = "TestUpdate"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim rs              As ADODB.Recordset
    Dim vBookmark       As Variant
    Dim sError          As String
    Dim lCount          As Long

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("update", STR_UPDATE_TABLE)
    TraceLog "=== " & FUNC_NAME
    Set cn = pvOpenConnection(sFile)
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseServer
    rs.Open "u", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
    TraceLog "--- opened"
    TestLog "  CursorType=" & rs.CursorType & ", LockType=" & rs.LockType
    AssertEqual adLockOptimistic, rs.LockType, "LockType"
    AssertTrue (rs!Name.Attributes And adFldUpdatable) <> 0, "name is updatable"
    AssertEqual 0, rs!Name.Attributes And adFldIsNullable, "NOT NULL name is not nullable"
    AssertTrue (rs!amount.Attributes And adFldIsNullable) <> 0, "amount is nullable"
    AssertTrue rs.Supports(adUpdate), "Supports(adUpdate)"
    AssertTrue rs.Supports(adAddNew), "Supports(adAddNew)"
    AssertTrue rs.Supports(adDelete), "Supports(adDelete)"
    AssertEqual 10, rs.RecordCount, "RecordCount"
    '--- edit
    rs.MoveFirst
    TraceLog "--- edit"
    rs!Name.Value = "changed 1"
    rs!amount.Value = 9.5
    rs!created.Value = DateSerial(2026, 12, 5)
    rs!note.Value = Null
    rs.Update
    TraceLog "--- edit done"
    AssertEqual "changed 1", rs!Name.Value, "edited name"
    AssertEqual "changed 1|9.5|2026-12-05 00:00:00|", pvQueryDb(sFile, "SELECT name || '|' || amount || '|' || created || '|' || ifnull(note, '') FROM u WHERE id = 1"), "edited row in db"
    rs.MoveNext
    AssertEqual 2, rs!id.Value, "next row after edit"
    rs.MovePrevious
    AssertEqual "changed 1", rs!Name.Value, "edited row read again"
    AssertEqual CCur(9.5), rs!amount.Value, "edited amount read again"
    AssertTrue IsNull(rs!note.Value), "edited note is Null"
    '--- add new
    TraceLog "--- addnew"
    rs.AddNew
    rs!Name.Value = "new 11"
    rs!amount.Value = 11
    rs.Update
    TraceLog "--- addnew done"
    AssertEqual 11, rs!id.Value, "new rowid"
    AssertEqual True, rs!flag.Value, "default of new row"
    AssertEqual 11, rs.RecordCount, "RecordCount after AddNew"
    vBookmark = rs.Bookmark
    rs.MoveFirst
    rs.Bookmark = vBookmark
    AssertEqual "new 11", rs!Name.Value, "new row by bookmark"
    rs.AddNew Array("id", "name"), Array(100, "new 100")
    AssertEqual 100, rs!id.Value, "explicit id"
    rs.MoveLast
    AssertEqual "new 100", rs!Name.Value, "last row is the newest"
    AssertEqual "12", pvQueryDb(sFile, "SELECT count(*) FROM u"), "rows in db after AddNew"
    '--- delete
    TraceLog "--- delete"
    rs.AbsolutePosition = 3
    AssertEqual 3, rs!id.Value, "row to delete"
    rs.Delete
    TraceLog "--- delete done"
    rs.MoveNext
    AssertEqual 4, rs!id.Value, "row after the deleted one"
    AssertEqual 3, rs.AbsolutePosition, "AbsolutePosition skips the deleted row"
    rs.MovePrevious
    AssertEqual 2, rs!id.Value, "row before the deleted one"
    AssertEqual 11, rs.RecordCount, "RecordCount after Delete"
    lCount = 0
    rs.MoveFirst
    Do While Not rs.EOF
        lCount = lCount + 1
        rs.MoveNext
    Loop
    AssertEqual 11, lCount, "rows scanned after Delete"
    AssertEqual "11", pvQueryDb(sFile, "SELECT count(*) FROM u"), "rows in db after Delete"
    '--- constraint violation
    rs.MoveFirst
    rs!Name.Value = "name 5"
    sError = pvUpdateError(rs)
    AssertTrue InStr(sError, "UNIQUE") > 0, "unique violation reported"
    rs.CancelUpdate
    AssertEqual "changed 1", rs!Name.Value, "row unchanged after CancelUpdate"
    '--- rolled back edit
    cn.BeginTrans
    rs!Name.Value = "rolled back"
    rs.Update
    cn.RollbackTrans
    AssertEqual "changed 1", pvQueryDb(sFile, "SELECT name FROM u WHERE id = 1"), "edit rolled back"
    '--- new rowid through the INTEGER PRIMARY KEY column
    rs.Close
    rs.Open "u", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
    rs.AbsolutePosition = 2
    rs!id.Value = 500
    rs.Update
    AssertEqual 500, rs!id.Value, "changed rowid"
    rs.MoveFirst
    rs.Move 1
    AssertEqual "name 2", rs!Name.Value, "row with changed rowid keeps its position"
    lCount = 0
    rs.MoveFirst
    Do While Not rs.EOF
        lCount = lCount + 1
        rs.MoveNext
    Loop
    AssertEqual 11, lCount, "rows scanned after rowid change"
    rs.Close
    '--- pessimistic is reported as batch by ADO but still writes on Update
    rs.Open "u", cn, adOpenKeyset, adLockPessimistic, adCmdTableDirect
    AssertEqual adLockBatchOptimistic, rs.LockType, "pessimistic LockType"
    rs.MoveFirst
    rs!amount.Value = 1.25
    rs.Update
    AssertEqual "1.25", pvQueryDb(sFile, "SELECT amount FROM u WHERE id = 1"), "pessimistic edit"
    rs.Close
    '--- batch updates
    TraceLog "--- batch"
    rs.Open "u", cn, adOpenKeyset, adLockBatchOptimistic, adCmdTableDirect
    TestLog "  batch LockType=" & rs.LockType
    AssertEqual adLockBatchOptimistic, rs.LockType, "batch LockType"
    rs.MoveFirst
    rs!Name.Value = "batch 1"
    rs.Update
    rs.MoveNext
    rs!Name.Value = "batch 2"
    rs.Update
    rs.AddNew Array("name"), Array("batch new")
    AssertEqual "changed 1", pvQueryDb(sFile, "SELECT name FROM u WHERE id = 1"), "batch edit still pending"
    rs.UpdateBatch
    TraceLog "--- batch done"
    AssertEqual "batch 1|batch 2|1", pvQueryDb(sFile, "SELECT (SELECT name FROM u WHERE id = 1) || '|' || (SELECT name FROM u WHERE id = 4) || '|' || (SELECT count(*) FROM u WHERE name = 'batch new')"), "batch written"
    rs.MoveFirst
    rs!Name.Value = "cancelled"
    rs.Update
    rs.CancelBatch
    rs.MoveFirst
    AssertEqual "batch 1", rs!Name.Value, "CancelBatch restores the row"
    AssertEqual "batch 1", pvQueryDb(sFile, "SELECT name FROM u WHERE id = 1"), "CancelBatch writes nothing"
    rs.Close
    '--- read-only stays read-only
    rs.Open "u", cn, adOpenKeyset, adLockReadOnly, adCmdTableDirect
    AssertEqual adLockReadOnly, rs.LockType, "read-only LockType"
    AssertTrue Not rs.Supports(adUpdate), "read-only cannot update"
    rs.Close
    cn.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Sub TestViews()
    Const FUNC_NAME     As String = "TestViews"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim rs              As ADODB.Recordset
    Dim vBookmark       As Variant
    Dim lCount          As Long

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("views", STR_KEYSET_TABLE & ";CREATE VIEW vk AS SELECT id, name, amount * 2 AS twice, created FROM k WHERE id <= 500 ORDER BY id DESC")
    TraceLog "=== " & FUNC_NAME
    Set cn = pvOpenConnection(sFile)
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseServer
    rs.Open "vk", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
    TestLog "  CursorType=" & rs.CursorType & ", LockType=" & rs.LockType
    AssertEqual adLockReadOnly, rs.LockType, "view is read-only"
    AssertTrue rs.Supports(adBookmark), "Supports(adBookmark)"
    AssertTrue Not rs.Supports(adUpdate), "view cannot update"
    AssertEqual 495, rs.RecordCount, "RecordCount"
    pvAssertField rs.Fields("id"), adInteger, 4
    pvAssertField rs.Fields("name"), adVarWChar, 50
    pvAssertField rs.Fields("twice"), adDouble, 8
    pvAssertField rs.Fields("created"), adDate, 8
    AssertEqual 1, pvQueryValue(cn, "SELECT count(*) FROM temp.sqlite_master WHERE name LIKE 'osq_snapshot_%'"), "snapshot table exists"
    '--- the snapshot keeps the order of the view
    rs.MoveFirst
    AssertEqual 499, rs!id.Value, "first id"
    AssertEqual 499 * 2.5, rs!twice.Value, "first twice"
    AssertEqual DateSerial(2026, 1, 1) + 499, rs!created.Value, "first created"
    rs.MoveLast
    AssertEqual 1, rs!id.Value, "last id"
    rs.AbsolutePosition = 100
    AssertEqual 399, rs!id.Value, "id at AbsolutePosition 100"
    vBookmark = rs.Bookmark
    rs.MoveFirst
    rs.Bookmark = vBookmark
    AssertEqual 399, rs!id.Value, "id at bookmark"
    '--- changes after the snapshot are not visible
    cn.Execute "UPDATE k SET name = 'changed' WHERE id = 399", , adExecuteNoRecords
    rs.Requery
    rs.AbsolutePosition = 100
    AssertEqual "changed", rs!Name.Value, "Requery takes a new snapshot"
    cn.Execute "UPDATE k SET name = 'changed again' WHERE id = 399", , adExecuteNoRecords
    rs.MoveFirst
    rs.AbsolutePosition = 100
    AssertEqual "changed", rs!Name.Value, "snapshot is static"
    lCount = 0
    rs.MoveFirst
    Do While Not rs.EOF
        lCount = lCount + 1
        rs.MoveNext
    Loop
    AssertEqual 495, lCount, "rows scanned"
    rs.Close
    AssertEqual 0, pvQueryValue(cn, "SELECT count(*) FROM temp.sqlite_master WHERE name LIKE 'osq_snapshot_%'"), "snapshot dropped on Close"
    '--- forward-only streams the view
    rs.Open "vk", cn, adOpenForwardOnly, adLockReadOnly, adCmdTableDirect
    AssertEqual 499, rs!id.Value, "forward-only first id"
    lCount = 0
    Do While Not rs.EOF
        lCount = lCount + 1
        rs.MoveNext
    Loop
    AssertEqual 495, lCount, "forward-only rows"
    AssertEqual 0, pvQueryValue(cn, "SELECT count(*) FROM temp.sqlite_master WHERE name LIKE 'osq_snapshot_%'"), "no snapshot for forward-only"
    rs.Close
    cn.Close
    '--- read-only connection
    Set cn = pvOpenConnection(sFile, ReadOnly:=True)
    rs.Open "vk", cn, adOpenStatic, adLockReadOnly, adCmdTableDirect
    AssertEqual 495, rs.RecordCount, "RecordCount on read-only connection"
    rs.Close
    cn.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Sub TestClientSide()
    Const FUNC_NAME     As String = "TestClientSide"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim rs              As ADODB.Recordset
    Dim sXml            As String
    Dim sError          As String
    Dim lCount          As Long

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("client", STR_UPDATE_TABLE & ";CREATE VIEW vu AS SELECT id, name, amount FROM u WHERE id > 2")
    TraceLog "=== " & FUNC_NAME
    Set cn = pvOpenConnection(sFile)
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    TraceLog "--- open table"
    rs.Open "u", cn, adOpenStatic, adLockBatchOptimistic, adCmdTableDirect
    TraceLog "--- opened"
    TestLog "  CursorType=" & rs.CursorType & ", LockType=" & rs.LockType
    AssertEqual 10, rs.RecordCount, "RecordCount"
    pvAssertField rs.Fields("name"), adVarWChar, 50
    TestLog "  id attributes=&H" & Hex$(rs!id.Attributes) & ", name attributes=&H" & Hex$(rs!Name.Attributes)
    AssertEqual 0, rs!Name.Attributes And adFldIsNullable, "NOT NULL name is not nullable"
    AssertEqual adFldIsNullable Or adFldMayBeNull, rs!amount.Attributes And (adFldIsNullable Or adFldMayBeNull), "amount is nullable"
    TestLog "  BASETABLENAME=" & pvTryProperty(rs!Name, "BASETABLENAME") & ", KEYCOLUMN=" & pvTryProperty(rs!id, "KEYCOLUMN")
    '--- Sort, Filter and Find come from the cursor engine
    rs.Sort = "amount DESC"
    rs.MoveFirst
    AssertEqual 10, rs!id.Value, "sorted first"
    rs.Sort = vbNullString
    rs.Filter = "id > 7"
    AssertEqual 3, rs.RecordCount, "filtered RecordCount"
    rs.Filter = adFilterNone
    rs.MoveFirst
    rs.Find "name = 'name 5'"
    AssertEqual 5, rs!id.Value, "Find"
    '--- disconnected recordset saved as XML and read back
    Set rs.ActiveConnection = Nothing
    sXml = App.Path & "\test_client.xml"
    pvDeleteFile sXml
    rs.Save sXml, adPersistXML
    rs.Close
    rs.Open sXml, , , , adCmdFile
    AssertEqual 10, rs.RecordCount, "RecordCount from XML"
    rs.Close
    pvDeleteFile sXml
    '--- edits through the cursor engine
    TraceLog "--- edit"
    rs.Open "u", cn, adOpenStatic, adLockOptimistic, adCmdTableDirect
    rs.Find "id = 2"
    rs!Name.Value = "client 2"
    TestLog "  update: " & pvUpdateError(rs)
    TraceLog "--- edit done"
    AssertEqual "client 2", pvQueryDb(sFile, "SELECT name FROM u WHERE id = 2"), "client-side edit"
    TraceLog "--- addnew"
    rs.AddNew Array("name", "amount"), Array("client new", 7)
    TraceLog "--- addnew done"
    AssertEqual 11, pvTryFieldValue(rs, "id"), "new id from @@IDENTITY"
    AssertEqual "1", pvQueryDb(sFile, "SELECT count(*) FROM u WHERE name = 'client new'"), "client-side AddNew"
    TraceLog "--- delete"
    rs.MoveFirst
    rs.Find "id = 3"
    rs.Delete
    TraceLog "--- delete done"
    AssertEqual "0", pvQueryDb(sFile, "SELECT count(*) FROM u WHERE id = 3"), "client-side Delete"
    '--- a row changed by someone else is a conflict
    rs.MoveFirst
    rs.Find "id = 4"
    pvExecuteRaw sFile, "UPDATE u SET name = 'someone else' WHERE id = 4"
    rs!Name.Value = "mine"
    sError = pvUpdateError(rs)
    AssertTrue LenB(sError) <> 0, "conflict reported"
    rs.CancelUpdate
    AssertEqual "someone else", pvQueryDb(sFile, "SELECT name FROM u WHERE id = 4"), "conflicting row kept"
    rs.Close
    '--- batch of edits
    rs.Open "u", cn, adOpenStatic, adLockBatchOptimistic, adCmdTableDirect
    rs.Find "id = 5"
    rs!amount.Value = 55
    rs.MoveNext
    rs!amount.Value = 66
    rs.UpdateBatch
    AssertEqual "55|66", pvQueryDb(sFile, "SELECT group_concat(amount, '|') FROM (SELECT amount FROM u WHERE id IN (5, 6) ORDER BY id)"), "client-side UpdateBatch"
    rs.Close
    '--- SQL text with a join edits the base table of the changed column
    rs.Open "SELECT u.id, u.name, n.n FROM u JOIN (SELECT 7 AS n) n ON u.id = n.n", cn, adOpenStatic, adLockOptimistic, adCmdText
    TestLog "  join: BASETABLENAME=" & pvTryProperty(rs!Name, "BASETABLENAME") & ", n BASETABLENAME=" & pvTryProperty(rs!n, "BASETABLENAME")
    rs!Name.Value = "joined 7"
    TestLog "  join update: " & pvUpdateError(rs)
    AssertEqual "joined 7", pvQueryDb(sFile, "SELECT name FROM u WHERE id = 7"), "edit through SQL text"
    rs.Close
    '--- a table without a primary key
    cn.Execute "CREATE TABLE np (name TEXT, qty INTEGER); INSERT INTO np VALUES ('a', 1), ('b', 1), ('c', 3)", , adExecuteNoRecords
    rs.Open "np", cn, adOpenStatic, adLockOptimistic, adCmdTableDirect
    AssertEqual 2, rs.Fields.Count, "hidden rowid is not a field"
    rs.Find "name = 'b'"
    rs!qty.Value = 11
    TestLog "  np update: " & pvUpdateError(rs)
    AssertEqual "1|11|3", pvQueryDb(sFile, "SELECT group_concat(qty, '|') FROM (SELECT qty FROM np ORDER BY rowid)"), "edit of a table without a key"
    rs.Close
    rs.CursorLocation = adUseServer
    rs.Open "np", cn, adOpenForwardOnly, adLockReadOnly, adCmdTableDirect
    AssertEqual 2, rs.Fields.Count, "hidden rowid is not a server-side field"
    AssertEqual "a", rs!Name.Value, "server-side forward read"
    rs.Close
    rs.CursorLocation = adUseClient
    '--- views read the same way
    rs.Open "vu", cn, adOpenStatic, adLockOptimistic, adCmdTableDirect
    lCount = rs.RecordCount
    AssertEqual 8, lCount, "view RecordCount"
    '--- column origins point to the base table, so the cursor engine edits through the view
    rs.Find "id = 5"
    rs!amount.Value = 55
    TestLog "  view update: " & pvUpdateError(rs)
    AssertEqual "55", pvQueryDb(sFile, "SELECT amount FROM u WHERE id = 5"), "edit through a view"
    rs.Close
    cn.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Sub TestExtras()
    Const FUNC_NAME     As String = "TestExtras"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim rs              As ADODB.Recordset
    Dim vBookmark       As Variant
    Dim cmd             As ADODB.Command

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("extras", STR_UPDATE_TABLE & ";CREATE VIEW vu AS SELECT id, name, amount FROM u WHERE id > 2" & _
        ";CREATE TABLE w (code TEXT PRIMARY KEY, qty INTEGER) WITHOUT ROWID;INSERT INTO w VALUES ('b', 2), ('a', 1), ('c', 3)" & _
        ";CREATE INDEX ix_u_name_amount ON u (name, amount DESC)")
    TraceLog "=== " & FUNC_NAME
    Set cn = pvOpenConnection(sFile)
    Set rs = New ADODB.Recordset
    TraceLog "--- server-side static SELECT"
    rs.Open "SELECT * FROM u WHERE id > 2", cn, adOpenStatic, adLockReadOnly, adCmdText
    AssertEqual adOpenStatic, rs.CursorType, "static SELECT CursorType"
    AssertEqual True, rs.Supports(adBookmark), "static SELECT bookmarks"
    AssertEqual 8, rs.RecordCount, "static SELECT RecordCount"
    rs.MoveLast
    vBookmark = rs.Bookmark
    rs.MoveFirst
    rs.Bookmark = vBookmark
    AssertEqual 10, rs!id.Value, "static SELECT bookmark"
    rs.Close
    '--- duplicate column names and expressions are copied by position
    rs.Open "SELECT a.id, b.id, a.amount * 2 AS dbl FROM u a JOIN u b ON b.id = a.id + 1 ORDER BY a.id DESC", cn, adOpenKeyset, adLockOptimistic, adCmdText
    AssertEqual adLockReadOnly, rs.LockType, "JOIN snapshot LockType"
    AssertEqual "9|3|adDouble", rs.RecordCount & "|" & rs.Fields.Count & "|" & IIf(rs.Fields(2).Type = adDouble, "adDouble", rs.Fields(2).Type), "JOIN snapshot shape"
    AssertEqual "9/10/27", rs.Fields(0).Value & "/" & rs.Fields(1).Value & "/" & rs.Fields(2).Value, "JOIN snapshot first row"
    rs.MoveLast
    AssertEqual "1/2/3", rs.Fields(0).Value & "/" & rs.Fields(1).Value & "/" & rs.Fields(2).Value, "JOIN snapshot last row"
    rs.Close
    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = cn
    cmd.CommandText = "SELECT id FROM u WHERE id > ? ORDER BY id"
    cmd.Parameters.Append cmd.CreateParameter("id", adInteger, adParamInput, , 7)
    rs.Open cmd, , adOpenStatic, adLockReadOnly
    AssertEqual "3|8", rs.RecordCount & "|" & rs!id.Value, "parameterized snapshot"
    rs.Close
    rs.Open "SELECT * FROM u WHERE id < 0", cn, adOpenStatic, adLockReadOnly, adCmdText
    AssertEqual "0|True|6", rs.RecordCount & "|" & rs.EOF & "|" & rs.Fields.Count, "empty snapshot"
    rs.Close
    TraceLog "--- WITHOUT ROWID"
    rs.Open "w", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
    AssertEqual "3|" & adLockReadOnly & "|True", rs.RecordCount & "|" & rs.LockType & "|" & rs.Supports(adBookmark), "WITHOUT ROWID snapshot"
    rs.MoveLast
    AssertEqual "c", rs!code.Value, "WITHOUT ROWID last row"
    rs.Close
    rs.CursorLocation = adUseClient
    rs.Open "w", cn, adOpenStatic, adLockOptimistic, adCmdTableDirect
    rs.Find "code = 'b'"
    rs!qty.Value = 20
    AssertEqual vbNullString, pvUpdateError(rs), "WITHOUT ROWID client-side update"
    AssertEqual 20, pvQueryValue(cn, "SELECT qty FROM w WHERE code = 'b'"), "WITHOUT ROWID updated value"
    rs.Close
    rs.CursorLocation = adUseServer
    TraceLog "--- server-side table find/resync"
    rs.Open "u", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
    TestLog "  supports find=" & rs.Supports(adFind) & ", resync=" & rs.Supports(adResync) & ", seek=" & rs.Supports(adSeek) & ", index=" & rs.Supports(adIndex)
    AssertEqual vbNullString, pvFindError(rs, "name = 'name 5'"), "server-side Find"
    AssertEqual 5, rs!id.Value, "found row"
    '--- a column is cached from its first read, one not read yet would show the update
    AssertEqual 7.5, rs!amount.Value, "value before UPDATE"
    cn.Execute "UPDATE u SET amount = 99 WHERE id = 5", , adExecuteNoRecords
    AssertEqual 7.5, rs!amount.Value, "cached value before Resync"
    AssertEqual vbNullString, pvResyncError(rs), "server-side Resync"
    AssertEqual 99, rs!amount.Value, "resynced value"
    rs.MovePrevious
    AssertEqual 6, rs!amount.Value, "previous row before UPDATE"
    cn.Execute "UPDATE u SET amount = 44 WHERE id = 4", , adExecuteNoRecords
    AssertEqual 44, rs!amount.UnderlyingValue, "underlying value"
    AssertEqual 6, rs!amount.Value, "value kept"
    rs.MoveNext
    cn.Execute "DELETE FROM u WHERE id = 5", , adExecuteNoRecords
    AssertEqual True, (LenB(pvResyncError(rs)) <> 0), "Resync of a deleted row fails"
    rs.Close
    TraceLog "--- client-side resync"
    rs.CursorLocation = adUseClient
    rs.Open "u", cn, adOpenStatic, adLockOptimistic, adCmdTableDirect
    rs.Find "id = 6"
    AssertEqual "note 6", rs!note.Value, "long text through a stream"
    cn.Execute "UPDATE u SET amount = 66, note = 'changed ' || hex(randomblob(2000)) WHERE id = 6", , adExecuteNoRecords
    AssertEqual vbNullString, pvResyncError(rs), "client-side Resync"
    AssertEqual 66, rs!amount.Value, "resynced amount"
    AssertEqual pvQueryDb(sFile, "SELECT note FROM u WHERE id = 6"), rs!note.Value, "resynced long text"
    rs!amount.Value = 67
    AssertEqual vbNullString, pvUpdateError(rs), "update after Resync"
    rs.Close
    rs.CursorLocation = adUseServer
    TraceLog "--- index and seek"
    rs.Open "u", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
    AssertEqual "True|True", rs.Supports(adIndex) & "|" & rs.Supports(adSeek), "supports index and seek"
    rs.Index = "ix_u_name_amount"
    AssertEqual "ix_u_name_amount", rs.Index, "current index"
    rs.MoveFirst
    AssertEqual "name 1|name 10|name 2", pvFieldValues(rs, "name", 3), "index order"
    rs.Seek Array("name 7"), adSeekFirstEQ
    AssertEqual 7, rs!id.Value, "seek first equal"
    AssertEqual "name 7|name 8", pvFieldValues(rs, "name", 2), "rows after seek"
    rs.Seek Array("name 75"), adSeekAfterEQ
    AssertEqual "name 8", rs!Name.Value, "seek after or equal"
    rs.Seek Array("name 75"), adSeekBeforeEQ
    AssertEqual "name 7", rs!Name.Value, "seek before or equal"
    rs.Seek Array("name 7", 10.5), adSeekFirstEQ
    AssertEqual 7, rs!id.Value, "seek on two key columns"
    rs.Seek Array("missing"), adSeekFirstEQ
    AssertEqual True, rs.EOF, "seek not found"
    rs.Index = "PRIMARY KEY"
    rs.Seek 4, adSeekFirstEQ
    AssertEqual "name 4", rs!Name.Value, "seek on the rowid"
    rs!amount.Value = 40
    rs.Update
    AssertEqual 40, pvQueryValue(cn, "SELECT amount FROM u WHERE id = 4"), "update after seek"
    rs.Index = vbNullString
    rs.MoveLast
    AssertEqual 10, rs!id.Value, "rowid order again"
    rs.Close
    TraceLog "--- schema"
    AssertEqual "9|u:TABLE|vu:VIEW|w:TABLE", pvSchemaInfo(cn, adSchemaTables, "TABLE_NAME", "TABLE_TYPE"), "schema tables"
    AssertEqual "9|vu:VIEW", pvSchemaInfo(cn, adSchemaTables, "TABLE_NAME", "TABLE_TYPE", Restrictions:=Array(Empty, Empty, Empty, "VIEW")), "schema views"
    AssertEqual "28|id:3|name:130|amount:6|created:7|flag:11|note:130", pvSchemaInfo(cn, adSchemaColumns, "COLUMN_NAME", "DATA_TYPE", Restrictions:=Array(Empty, Empty, "u")), "schema columns"
    AssertEqual "28|name:50", pvSchemaInfo(cn, adSchemaColumns, "COLUMN_NAME", "CHARACTER_MAXIMUM_LENGTH", Restrictions:=Array(Empty, "main", "u", "name")), "schema column size"
    AssertEqual "28|name:False", pvSchemaInfo(cn, adSchemaColumns, "COLUMN_NAME", "IS_NULLABLE", Restrictions:=Array(Empty, Empty, "u", "name")), "schema NOT NULL"
    AssertEqual "8|id:1", pvSchemaInfo(cn, adSchemaPrimaryKeys, "COLUMN_NAME", "ORDINAL", Restrictions:=Array(Empty, Empty, "u")), "schema primary keys"
    AssertEqual "9", pvSchemaInfo(cn, adSchemaTables, "TABLE_NAME", "TABLE_TYPE", Restrictions:=Array(Empty, "other")), "schema restriction without rows"
    AssertEqual "25|PRIMARY KEY:id|ix_u_name_amount:name|ix_u_name_amount:amount|sqlite_autoindex_u_1:name", _
        pvSchemaInfo(cn, adSchemaIndexes, "INDEX_NAME", "COLUMN_NAME", Restrictions:=Array(Empty, Empty, Empty, Empty, "u")), "schema indexes"
    AssertEqual "25|PRIMARY KEY:True|ix_u_name_amount:False|ix_u_name_amount:False|sqlite_autoindex_u_1:False|sqlite_autoindex_w_1:True", _
        pvSchemaInfo(cn, adSchemaIndexes, "INDEX_NAME", "CLUSTERED"), "schema indexes clustered"
    AssertEqual "25|name:1|amount:2", pvSchemaInfo(cn, adSchemaIndexes, "COLUMN_NAME", "COLLATION", Restrictions:=Array(Empty, Empty, "ix_u_name_amount")), "schema index collation"
    TraceLog "--- schema foreign keys and views"
    cn.Execute "CREATE UNIQUE INDEX ix_w_qty_code ON w (qty, code);" & _
        "CREATE TABLE fk (id INTEGER PRIMARY KEY REFERENCES u ON DELETE CASCADE, u_name TEXT REFERENCES u (name) ON UPDATE SET NULL ON DELETE RESTRICT, " & _
        "code TEXT, qty INTEGER, other_id INTEGER, FOREIGN KEY (qty, code) REFERENCES w (qty, code), FOREIGN KEY (other_id) REFERENCES u);" & _
        "CREATE VIEW vw AS SELECT code FROM w;CREATE TRIGGER vu_delete INSTEAD OF DELETE ON vu BEGIN DELETE FROM u WHERE id = old.id; END", , adExecuteNoRecords
    AssertEqual "18|FK_fk_u:id|FK_fk_u_2:name|FK_fk_w:qty|FK_fk_w:code|FK_fk_u_3:id", pvSchemaInfo(cn, adSchemaForeignKeys, "FK_NAME", "PK_COLUMN_NAME"), "schema foreign keys"
    AssertEqual "18|id:PRIMARY KEY|u_name:sqlite_autoindex_u_1|qty:ix_w_qty_code|code:ix_w_qty_code|other_id:PRIMARY KEY", _
        pvSchemaInfo(cn, adSchemaForeignKeys, "FK_COLUMN_NAME", "PK_NAME"), "schema foreign key PK_NAME"
    AssertEqual "18|id:NO ACTION|u_name:SET NULL|qty:NO ACTION|code:NO ACTION|other_id:NO ACTION", pvSchemaInfo(cn, adSchemaForeignKeys, "FK_COLUMN_NAME", "UPDATE_RULE"), "schema foreign key UPDATE_RULE"
    AssertEqual "18|id:CASCADE|u_name:NO ACTION|qty:NO ACTION|code:NO ACTION|other_id:NO ACTION", pvSchemaInfo(cn, adSchemaForeignKeys, "FK_COLUMN_NAME", "DELETE_RULE"), "schema foreign key DELETE_RULE"
    AssertEqual "18|qty:1|code:2", pvSchemaInfo(cn, adSchemaForeignKeys, "FK_COLUMN_NAME", "ORDINAL", Restrictions:=Array(Empty, Empty, "w")), "schema foreign keys of a parent"
    AssertEqual "18", pvSchemaInfo(cn, adSchemaForeignKeys, "FK_COLUMN_NAME", "ORDINAL", Restrictions:=Array(Empty, Empty, Empty, Empty, "main", "u")), "schema foreign keys of a table without"
    AssertEqual "9|vu:True|vw:False", pvSchemaInfo(cn, adSchemaViews, "TABLE_NAME", "IS_UPDATABLE"), "schema views updatable"
    AssertEqual "9|vw:CREATE VIEW vw AS SELECT code FROM w", pvSchemaInfo(cn, adSchemaViews, "TABLE_NAME", "VIEW_DEFINITION", Restrictions:=Array(Empty, Empty, "vw")), "schema view definition"
    cn.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

'--- 100 columns x 100k rows walked like GridEx: bookmarks in blocks of 100, then random rows by bookmark
Private Sub TestPerformance()
    Const FUNC_NAME     As String = "TestPerformance"
    Const LNG_ROWS      As Long = 100000
    Const LNG_COLUMNS   As Long = 100
    Dim sFile           As String
    Dim dblTimer        As Double
    Dim cn              As ADODB.Connection
    Dim rs              As ADODB.Recordset
    Dim aBookmarks()    As Variant
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim oField          As ADODB.Field
    Dim vValue          As Variant

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = App.Path & "\test_perf.db"
    If LenB(Dir$(sFile)) = 0 Then
        dblTimer = Timer
        pvCreatePerfDb sFile, LNG_ROWS, LNG_COLUMNS
        TestLog "  create: " & Format$(Timer - dblTimer, "0.00") & " s"
    End If
    TestLog "  private bytes before: " & pvGetPrivateMB() & " MB"
    dblTimer = Timer
    Set cn = pvOpenConnection(sFile)
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseServer
    rs.Open "p", cn, adOpenKeyset, adLockReadOnly, adCmdTableDirect
    AssertEqual LNG_ROWS, rs.RecordCount, "RecordCount"
    TestLog "  open: " & Format$(Timer - dblTimer, "0.00") & " s"
    dblTimer = Timer
    ReDim aBookmarks(0 To LNG_ROWS - 1) As Variant
    rs.CacheSize = 100
    rs.MoveFirst
    Do While Not rs.EOF
        aBookmarks(lCount) = rs.Bookmark
        lCount = lCount + 1
        rs.MoveNext
    Loop
    rs.CacheSize = 1
    AssertEqual LNG_ROWS, lCount, "bookmarks collected"
    TestLog "  bookmark walk: " & Format$(Timer - dblTimer, "0.00") & " s, private bytes " & pvGetPrivateMB() & " MB"
    dblTimer = Timer
    Rnd -1
    Randomize 42
    For lIdx = 1 To 5000
        rs.Bookmark = aBookmarks(Int(Rnd * LNG_ROWS))
        For Each oField In rs.Fields
            vValue = oField.Value
        Next
    Next
    TestLog "  5000 random rows x " & LNG_COLUMNS & " fields: " & Format$(Timer - dblTimer, "0.00") & " s, private bytes " & pvGetPrivateMB() & " MB"
    dblTimer = Timer
    rs.MoveFirst
    Do While Not rs.EOF
        For Each oField In rs.Fields
            vValue = oField.Value
        Next
        rs.MoveNext
    Loop
    TestLog "  full scan reading all fields: " & Format$(Timer - dblTimer, "0.00") & " s, private bytes " & pvGetPrivateMB() & " MB"
    rs.Close
    '--- view snapshot of the whole table
    cn.Execute "CREATE TEMP VIEW pv AS SELECT * FROM p", , adExecuteNoRecords
    dblTimer = Timer
    rs.Open "pv", cn, adOpenStatic, adLockReadOnly, adCmdTableDirect
    AssertEqual LNG_ROWS, rs.RecordCount, "view RecordCount"
    TestLog "  view snapshot open: " & Format$(Timer - dblTimer, "0.00") & " s, private bytes " & pvGetPrivateMB() & " MB"
    rs.Close
    cn.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

'--- Filter and Sort on a server cursor go through IRowsetView, rows and order must match the client cursor
Private Sub TestServerFilter()
    Const FUNC_NAME     As String = "TestServerFilter"
    Dim sSql            As String
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim vLocation       As Variant
    Dim rs              As ADODB.Recordset
    Dim dblTimer        As Double
    Dim rsClone         As ADODB.Recordset
    Dim lCount          As Long
    Dim rsServer        As ADODB.Recordset
    Dim rsClient        As ADODB.Recordset
    Dim vFilter         As Variant
    Dim vCase           As Variant
    Dim vEngine         As Variant
    Dim cnRx            As ADODB.Connection
    Dim rsRx            As ADODB.Recordset
    Dim vSort           As Variant
    Dim vBookmark       As Variant

    On Error GoTo EH
    TestBegin FUNC_NAME
    sSql = "CREATE TABLE f (id INTEGER PRIMARY KEY, Code VARCHAR(20), Name VARCHAR(100), Note VARCHAR(50));" & _
        "WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i + 1 FROM n WHERE i < 2000) " & _
        "INSERT INTO f SELECT i, CAST(i AS TEXT), 'name ' || (i * 7919 % 2000), CASE WHEN i % 10 = 0 THEN NULL " & _
        "WHEN i % 3 = 0 THEN 'Алфа ' || i WHEN i % 3 = 1 THEN 'алфа ' || i ELSE 'БЕТА ' || (i % 7) END FROM n"
    sFile = pvCreateDb("filter", sSql)
    Set cn = pvOpenConnection(sFile, ReadOnly:=True)
    For Each vLocation In Array(adUseServer, adUseClient)
        TraceLog "=== " & FUNC_NAME & " " & vLocation
        Set rs = New ADODB.Recordset
        rs.CursorLocation = vLocation
        rs.Open "f", cn, adOpenKeyset, adLockReadOnly, adCmdTableDirect
        dblTimer = Timer
        Set rsClone = rs.Clone(adLockReadOnly)
        rsClone.CacheSize = 1
        rsClone.Filter = "(Name LIKE 'name 1*') OR (Code LIKE '1*')"
        lCount = 0
        Do While Not rsClone.EOF
            lCount = lCount + 1
            rsClone.MoveNext
        Loop
        TraceLog "=== " & FUNC_NAME & " done"
        AssertEqual pvQueryValue(cn, "SELECT count(*) FROM f WHERE Name LIKE 'name 1%' OR Code LIKE '1%'"), lCount, "filtered rows " & vLocation
        AssertEqual lCount, rsClone.RecordCount, "filtered RecordCount " & vLocation
        TestLog "  " & IIf(vLocation = adUseClient, "client", "server") & ": " & lCount & " rows, " & Format$(Timer - dblTimer, "0.000") & " s"
        rsClone.Close
        rs.Close
    Next
    Set rsServer = pvOpenFilterTable(cn, adUseServer, adLockReadOnly)
    Set rsClient = pvOpenFilterTable(cn, adUseClient, adLockReadOnly)
    For Each vFilter In Array("Note LIKE 'алфа*'", "Note LIKE '*ЕТА 3*'", "Name = 'NAME 5'", "Name <> 'name 5'", "Note <> 'алфа 1'", _
            "Note = 'АЛФА 3'", "id > 1500 AND Code < '1600'", "id < 10 OR id > 1990", "Code >= '1995'", "Note < 'б'", "Note >= 'АЛФА 5'", _
            "(Note LIKE '*алфа*' AND Note LIKE '*1*') OR (Note LIKE '*алфа*' AND Code LIKE '*1*') OR (Code LIKE '*22*' AND Note LIKE '*1*') OR (Code LIKE '*22*' AND Code LIKE '*1*')")
        TraceLog "=== " & FUNC_NAME & " filter " & vFilter
        rsServer.Filter = vFilter
        rsClient.Filter = vFilter
        AssertEqual pvGetIdsSignature(rsClient), pvGetIdsSignature(rsServer), "filter " & vFilter
    Next
    '--- 'GLOB(pattern)' on the server cursor: * and ? stay wildcards, [ is literal, case is ignored
    For Each vCase In Array( _
            Array("Code LIKE 'GLOB(*5)'", "Code GLOB '*5'"), _
            Array("Note LIKE 'GLOB(*3*)'", "Note GLOB '*3*'"), _
            Array("Code = 'GLOB(1?3)'", "Code GLOB '1?3'"), _
            Array("Code <> 'GLOB(*12)'", "Code NOT GLOB '*12'"), _
            Array("Name LIKE 'GLOB(NAME 1*5)'", "Name GLOB 'name 1*5'"), _
            Array("Code LIKE 'GLOB([1]*)'", "0"), _
            Array("Code LIKE 'GLOB(*5|*12)'", "Code GLOB '*5' OR Code GLOB '*12'"), _
            Array("Code <> 'GLOB(*5|1?3)'", "NOT (Code GLOB '*5' OR Code GLOB '1?3')"), _
            Array("Code LIKE 'GLOB(*5|*12)' OR Name LIKE 'GLOB(*0)'", "Code GLOB '*5' OR Code GLOB '*12' OR Name GLOB '*0'"), _
            Array("Code LIKE 'GLOB(*5)' AND Name LIKE 'GLOB(*0)'", "Code GLOB '*5' AND Name GLOB '*0'"))
        TraceLog "=== " & FUNC_NAME & " glob " & vCase(0)
        rsServer.Filter = vCase(0)
        AssertEqual pvGetExpectedSignature(cn, CStr(vCase(1))), pvGetIdsSignature(rsServer), CStr(vCase(0))
    Next
    '--- 'REGEXP(pattern)' with each Regexp Engine: Auto is ext/misc/regexp.c of the static build or else VBScript.RegExp,
    '--- Builtin leaves winsqlite3.dll without regexp
    For Each vEngine In Array("Auto", "Builtin", "VBScript")
        Set cnRx = SqliteOpenConnection("Data Source=""" & sFile & """;Mode=Read;Regexp Engine=" & vEngine)
        Set rsRx = pvOpenFilterTable(cnRx, adUseServer, adLockReadOnly)
        If pvQueryValue(cnRx, "SELECT count(*) FROM pragma_function_list WHERE name = 'regexp'") > 0 Then
            For Each vCase In Array( _
                    Array("Code LIKE 'REGEXP(^1\d5$)'", "Code GLOB '1[0-9]5'"), _
                    Array("Code LIKE 'REGEXP(^1.*5$)'", "Code GLOB '1*5'"), _
                    Array("Code = 'REGEXP(^(12|34)\d$)'", "Code GLOB '12[0-9]' OR Code GLOB '34[0-9]'"), _
                    Array("Code <> 'REGEXP(5$)'", "Code NOT GLOB '*5'"), _
                    Array("Name LIKE 'REGEXP(^NAME)'", "0"), _
                    Array("Note LIKE 'REGEXP(^Алфа 1\d$)'", "Note GLOB 'Алфа 1[0-9]'"), _
                    Array("Note LIKE 'REGEXP(^[Аа]лфа 7)' AND Code LIKE 'REGEXP(0$)'", "Note GLOB '[Аа]лфа 7*' AND Code GLOB '*0'"))
                TraceLog "=== " & FUNC_NAME & " regexp " & vEngine & " " & vCase(0)
                rsRx.Filter = vCase(0)
                AssertEqual pvGetExpectedSignature(cn, CStr(vCase(1))), pvGetIdsSignature(rsRx), vEngine & " " & vCase(0)
            Next
        Else
            AssertEqual "Builtin", vEngine, "no regexp with Regexp Engine=" & vEngine
            AssertTrue LenB(pvFilterError(rsRx, "Code LIKE 'REGEXP(5$)'")) <> 0, "REGEXP without regexp"
        End If
        '--- only VBScript.RegExp has (?i) and lookahead
        If vEngine = "VBScript" Then
            For Each vCase In Array( _
                    Array("Note = 'REGEXP((?i)^алфа 1\d$)'", "Note GLOB '[Аа]лфа 1[0-9]'"), _
                    Array("Code = 'REGEXP(^(?!1)\d{2}$)'", "length(Code) = 2 AND Code NOT GLOB '1*'"))
                TraceLog "=== " & FUNC_NAME & " regexp " & vEngine & " " & vCase(0)
                rsRx.Filter = vCase(0)
                AssertEqual pvGetExpectedSignature(cn, CStr(vCase(1))), pvGetIdsSignature(rsRx), vEngine & " " & vCase(0)
            Next
            AssertTrue LenB(pvFilterError(rsRx, "Code = 'REGEXP(([)'")) <> 0, "invalid pattern"
        End If
        rsRx.Close
        cnRx.Close
    Next
    rsServer.Filter = adFilterNone
    rsClient.Filter = adFilterNone
    For Each vSort In Array("Name DESC, id", "Note, id", "Code DESC")
        TraceLog "=== " & FUNC_NAME & " sort " & vSort
        rsServer.Sort = vSort
        rsClient.Sort = vSort
        AssertEqual pvGetIdsSignature(rsClient), pvGetIdsSignature(rsServer), "sort " & vSort
    Next
    TraceLog "=== " & FUNC_NAME & " filter and sort"
    rsServer.Filter = "Note LIKE '*а 1*'"
    rsClient.Filter = "Note LIKE '*а 1*'"
    AssertEqual pvGetIdsSignature(rsClient), pvGetIdsSignature(rsServer), "filter and sort"
    TraceLog "=== " & FUNC_NAME & " navigation"
    rsServer.Sort = vbNullString
    rsServer.Filter = "id < 10 OR id > 1990"
    rsServer.MoveLast
    AssertEqual 2000, rsServer!id.Value, "MoveLast"
    AssertEqual rsServer.RecordCount, rsServer.AbsolutePosition, "AbsolutePosition of last"
    rsServer.MovePrevious
    AssertEqual 1999, rsServer!id.Value, "MovePrevious"
    rsServer.AbsolutePosition = 3
    AssertEqual 3, rsServer!id.Value, "AbsolutePosition = 3"
    vBookmark = rsServer.Bookmark
    rsServer.MoveFirst
    rsServer.Bookmark = vBookmark
    AssertEqual 3, rsServer!id.Value, "Bookmark"
    rsServer.Close
    rsClient.Close
    cn.Close
    TraceLog "=== " & FUNC_NAME & " edits"
    AssertEqual pvEditFiltered(pvCreateDb("filter_c", sSql), adUseClient), pvEditFiltered(pvCreateDb("filter_s", sSql), adUseServer), "edits in a filter"
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Function pvOpenFilterTable(cn As ADODB.Connection, ByVal eLocation As ADODB.CursorLocationEnum, ByVal eLock As ADODB.LockTypeEnum) As ADODB.Recordset
    Set pvOpenFilterTable = New ADODB.Recordset
    pvOpenFilterTable.CursorLocation = eLocation
    pvOpenFilterTable.Open "f", cn, adOpenKeyset, eLock, adCmdTableDirect
End Function

'--- row count and an order-sensitive checksum of the ids
Private Function pvGetIdsSignature(rs As ADODB.Recordset) As String
    Dim lCount          As Long
    Dim dblSum          As Double

    If Not (rs.BOF And rs.EOF) Then
        rs.MoveFirst
    End If
    Do While Not rs.EOF
        lCount = lCount + 1
        dblSum = dblSum + lCount * rs!id.Value
        rs.MoveNext
    Loop
    pvGetIdsSignature = lCount & " rows, sum " & dblSum & ", RecordCount " & rs.RecordCount
End Function

'--- adds and deletes rows through a filter, returns the rows seen after each step
Private Function pvEditFiltered(sFile As String, ByVal eLocation As ADODB.CursorLocationEnum) As String
    Dim cn              As ADODB.Connection
    Dim rs              As ADODB.Recordset

    Set cn = pvOpenConnection(sFile)
    Set rs = pvOpenFilterTable(cn, eLocation, adLockOptimistic)
    rs.Filter = "Note LIKE 'алфа 1*'"
    pvEditFiltered = pvGetIdsSignature(rs)
    rs.AddNew
    rs!id.Value = 5000
    rs!Code.Value = "new"
    rs!Note.Value = "zzz"
    rs.Update
    pvEditFiltered = pvEditFiltered & " | added " & pvGetIdsSignature(rs)
    rs.MoveFirst
    rs.MoveNext
    rs.Delete
    rs.MoveNext
    pvEditFiltered = pvEditFiltered & " | next after delete " & rs!id.Value
    pvEditFiltered = pvEditFiltered & " | deleted " & pvGetIdsSignature(rs)
    rs.MoveFirst
    rs!Note.Value = "yyy"
    rs.Update
    pvEditFiltered = pvEditFiltered & " | changed " & pvGetIdsSignature(rs)
    rs.Close
    cn.Close
End Function

'--- Field LIKE 'MATCH(query)' on a server cursor is an FTS query: a temp FTS4 index kept in sync with writes,
'--- refilled after other connections commit, or the database's own FTS table with content= the table
Private Sub TestFtsFilter()
    Const FUNC_NAME     As String = "TestFtsFilter"
    Dim sSql            As String
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim rs              As ADODB.Recordset
    Dim vCase           As Variant
    Dim cnOther         As ADODB.Connection
    Dim lTempCount      As Long

    On Error GoTo EH
    TestBegin FUNC_NAME
    sSql = "CREATE TABLE f (id INTEGER PRIMARY KEY, Code VARCHAR(20), Name VARCHAR(100), Note VARCHAR(50), Uid UNIQUEIDENTIFIER, Memo TEXT);" & _
        "WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i + 1 FROM n WHERE i < 2000) " & _
        "INSERT INTO f (id, Code, Name, Note, Uid) SELECT i, CAST(i AS TEXT), 'name ' || (i * 7919 % 2000), CASE WHEN i % 10 = 0 THEN NULL " & _
        "WHEN i % 3 = 0 THEN 'Алфа ' || i WHEN i % 3 = 1 THEN 'алфа ' || i ELSE 'БЕТА ' || (i % 7) END, '00000000-0000-0000-0000-' || printf('%012d', i) FROM n;" & _
        "UPDATE f SET Memo = Note;" & _
        "CREATE VIEW v AS SELECT * FROM f"
    sFile = pvCreateDb("fts", sSql)
    Set cn = pvOpenConnection(sFile)
    TestLog "  sqlite " & pvQueryValue(cn, "SELECT sqlite_version()") & ", fts5 " & pvQueryValue(cn, "SELECT sqlite_compileoption_used('ENABLE_FTS5')")
    Set rs = pvOpenFilterTable(cn, adUseServer, adLockOptimistic)
    '--- filter and the WHERE of the rows it has to return
    For Each vCase In Array( _
            Array("Note LIKE 'MATCH(алфа)'", "id % 10 <> 0 AND id % 3 <> 2"), _
            Array("Note LIKE 'MATCH(бета 3)'", "id % 10 <> 0 AND id % 3 = 2 AND id % 7 = 3"), _
            Array("Note LIKE 'MATCH(алф*)'", "id % 10 <> 0 AND id % 3 <> 2"), _
            Array("Note LIKE 'MATCH(бета OR 15)'", "id % 10 <> 0 AND (id % 3 = 2 OR id = 15)"), _
            Array("Note = 'MATCH(алфа 1)'", "id = 1"), _
            Array("Note <> 'MATCH(алфа)'", "NOT (id % 10 <> 0 AND id % 3 <> 2)"), _
            Array("Note LIKE 'MATCH(алфа)' AND id < 100", "id < 100 AND id % 10 <> 0 AND id % 3 <> 2"), _
            Array("Note LIKE 'MATCH(бета)' OR id = 3", "(id % 10 <> 0 AND id % 3 = 2) OR id = 3"), _
            Array("Name LIKE 'MATCH(NAME)'", "1"), _
            Array("Note LIKE 'match(алфа)'", "0"), _
            Array("Note LIKE 'MATCH(алфа'", "0"), _
            Array("Note LIKE 'MATCH алфа'", "0"), _
            Array("Name LIKE 'MATCH(*: name 1)'", "id * 7919 % 2000 = 1 OR id = 1 OR (id % 10 <> 0 AND id % 3 = 2 AND id % 7 = 1)"), _
            Array("Name LIKE 'MATCH({Name Note}: name алфа)'", "id % 10 <> 0 AND id % 3 <> 2"), _
            Array("Name LIKE 'MATCH(*: ""алфа 1"")'", "id = 1"), _
            Array("Name LIKE 'MATCH(*: бет* NOT 3)'", "id % 10 <> 0 AND id % 3 = 2 AND id % 7 <> 3 AND id * 7919 % 2000 <> 3"), _
            Array("Code LIKE 'MATCH({Code Note}: 3)'", "id = 3 OR (id % 10 <> 0 AND id % 3 = 2 AND id % 7 = 3)"), _
            Array("Note LIKE 'MATCH({Code, [Note]}: 3)'", "id = 3 OR (id % 10 <> 0 AND id % 3 = 2 AND id % 7 = 3)"), _
            Array("Note LIKE 'MATCH(Name: name 1)'", "id * 7919 % 2000 = 1"), _
            Array("Note LIKE 'MATCH([Code]: 15)'", "id = 15"), _
            Array("Note LIKE 'MATCH(*: алфа OR бета)'", "id % 10 <> 0"), _
            Array("Note <> 'MATCH({Name Code}: name 1)' AND id < 50", "id < 50 AND NOT (id * 7919 % 2000 = 1 OR id = 1)"), _
            Array("Note LIKE 'MATCH(*: 0000*)'", "0"))
        TraceLog "=== " & FUNC_NAME & " " & vCase(0)
        rs.Filter = vCase(0)
        AssertEqual pvGetExpectedSignature(cn, CStr(vCase(1))), pvGetIdsSignature(rs), CStr(vCase(0))
    Next
    '--- criteria on a long (TEXT) column, several rows of filter data, groups in parentheses
    For Each vCase In Array( _
            Array("Memo LIKE 'MATCH(алфа)' OR Memo LIKE 'MATCH(бета)'", "id % 10 <> 0"), _
            Array("Memo = 'алфа 1' OR Memo = 'Алфа 3'", "id IN (1, 3)"), _
            Array("Memo LIKE 'MATCH(алфа 1)'", "id = 1"), _
            Array("Name LIKE 'MATCH(*: (name 1) OR (алфа 1))'", "id * 7919 % 2000 = 1 OR id = 1 OR (id % 10 <> 0 AND id % 3 = 2 AND id % 7 = 1)"))
        TraceLog "=== " & FUNC_NAME & " " & vCase(0)
        rs.Filter = vCase(0)
        AssertEqual pvGetExpectedSignature(cn, CStr(vCase(1))), pvGetIdsSignature(rs), CStr(vCase(0))
    Next
    AssertEqual 1&, CLng(pvQueryValue(cn, "SELECT count(*) FROM temp.sqlite_master WHERE name LIKE 'osq_fts_%' AND sql LIKE 'CREATE VIRTUAL TABLE%'")), _
        "one temp index for all columns"
    AssertEqual True, LenB(pvFilterError(rs, "Note LIKE 'MATCH({Note id}: 1)'")) <> 0, "match on a number column"
    AssertEqual True, LenB(pvFilterError(rs, "Note LIKE 'MATCH({Note Nope}: 1)'")) <> 0, "match on an unknown column"
    AssertEqual True, LenB(pvFilterError(rs, "Note LIKE 'MATCH(Uid: 0000*)'")) <> 0, "match on a GUID column"
    TraceLog "=== " & FUNC_NAME & " sort"
    rs.Filter = "Note LIKE 'MATCH(алфа 2*)'"
    rs.Sort = "id DESC"
    AssertEqual 298, rs!id.Value, "sorted first id"
    rs.Sort = vbNullString
    '--- own writes reach the temp index through its triggers
    TraceLog "=== " & FUNC_NAME & " writes"
    rs.Filter = adFilterNone
    rs.AddNew
    rs!id.Value = 5000
    rs!Note.Value = "Гама нова"
    rs.Update
    rs.Filter = "Note LIKE 'MATCH(гама)'"
    AssertEqual 1, rs.RecordCount, "added row matches"
    rs!Note.Value = "zzz"
    rs.Update
    rs.Filter = "Note LIKE 'MATCH(гама)'"
    AssertEqual 0, rs.RecordCount, "edited row no longer matches"
    rs.Filter = "Note LIKE 'MATCH(zzz)'"
    AssertEqual 1, rs.RecordCount, "edited row matches its new text"
    rs.Delete
    rs.Filter = "Note LIKE 'MATCH(zzz)'"
    AssertEqual 0, rs.RecordCount, "deleted row"
    rs.Close
    '--- a commit of another connection refills the temp index
    TraceLog "=== " & FUNC_NAME & " other connection"
    Set cnOther = pvOpenConnection(sFile)
    cnOther.Execute "INSERT INTO f (id, Note) VALUES (6000, 'Гама друга')"
    cnOther.Close
    Set rs = pvOpenFilterTable(cn, adUseServer, adLockReadOnly)
    rs.Filter = "Note LIKE 'MATCH(гама)'"
    AssertEqual 1, rs.RecordCount, "row of another connection"
    rs.Close
    '--- a view scrolls over a temp snapshot, its index goes away with the rowset
    TraceLog "=== " & FUNC_NAME & " view"
    lTempCount = pvQueryValue(cn, "SELECT count(*) FROM temp.sqlite_master WHERE name LIKE 'osq_fts_%' AND type = 'table'")
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseServer
    rs.Open "v", cn, adOpenKeyset, adLockReadOnly, adCmdTableDirect
    rs.Filter = "Note LIKE 'MATCH(бета)'"
    AssertEqual CLng(pvQueryValue(cn, "SELECT count(*) FROM f WHERE id < 5000 AND id % 10 <> 0 AND id % 3 = 2")), rs.RecordCount, "view"
    rs.Close
    Set rs = Nothing
    AssertEqual lTempCount, CLng(pvQueryValue(cn, "SELECT count(*) FROM temp.sqlite_master WHERE name LIKE 'osq_fts_%' AND type = 'table'")), "view index dropped"
    cn.Close
    '--- the database's own FTS table, on a read-only connection
    TraceLog "=== " & FUNC_NAME & " own fts table"
    sFile = pvCreateDb("fts_own", sSql & ";CREATE VIRTUAL TABLE f_fts USING fts4(content=""f"", Note, tokenize=unicode61);INSERT INTO f_fts(f_fts) VALUES ('rebuild')" & _
        ";CREATE VIRTUAL TABLE f_all USING fts4(content=""f"", Code, Name, Note, Memo, tokenize=unicode61);INSERT INTO f_all(f_all) VALUES ('rebuild')")
    Set cn = pvOpenConnection(sFile, ReadOnly:=True)
    Set rs = pvOpenFilterTable(cn, adUseServer, adLockReadOnly)
    rs.Filter = "Note LIKE 'MATCH(алфа)'"
    AssertEqual pvGetExpectedSignature(cn, "id % 10 <> 0 AND id % 3 <> 2"), pvGetIdsSignature(rs), "own fts table"
    '--- FTS4 limits the words to some of its columns one by one
    For Each vCase In Array( _
            Array("Note LIKE 'MATCH({Name Note}: name алфа)'", "id % 10 <> 0 AND id % 3 <> 2"), _
            Array("Note LIKE 'MATCH({Name Code}: name 1)'", "id * 7919 % 2000 = 1 OR id = 1"), _
            Array("Note LIKE 'MATCH({Name Note}: ""алфа 1"")'", "id = 1"), _
            Array("Note LIKE 'MATCH({Name Note}: name алф* NOT бета)'", "id % 10 <> 0 AND id % 3 <> 2"), _
            Array("Note LIKE 'MATCH(*: name 1)'", "id * 7919 % 2000 = 1 OR id = 1 OR (id % 10 <> 0 AND id % 3 = 2 AND id % 7 = 1)"))
        TraceLog "=== " & FUNC_NAME & " own " & vCase(0)
        rs.Filter = vCase(0)
        AssertEqual pvGetExpectedSignature(cn, CStr(vCase(1))), pvGetIdsSignature(rs), "own " & vCase(0)
    Next
    AssertEqual 0&, CLng(pvQueryValue(cn, "SELECT count(*) FROM temp.sqlite_master WHERE name LIKE 'osq_fts_%'")), "no temp index"
    rs.Close
    cn.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

'--- pvGetIdsSignature of the rows of f matching sWhere in id order
Private Function pvGetExpectedSignature(cn As ADODB.Connection, sWhere As String) As String
    Dim rs              As ADODB.Recordset

    Set rs = cn.Execute("SELECT count(*), coalesce(sum(n * id), 0) FROM (SELECT id, row_number() OVER (ORDER BY id) AS n FROM f WHERE " & sWhere & ")")
    pvGetExpectedSignature = rs.Fields(0).Value & " rows, sum " & CDbl(rs.Fields(1).Value) & ", RecordCount " & rs.Fields(0).Value
End Function

'--- every value of a filtered and sorted server recordset against a client one, also after edits through it,
'--- Cursor Cache Rows=200 keeps two cache blocks so the scattered rows of the sort reuse them all the time
'--- rs.Find on a server-side recordset goes through IRowsetFind and finds the rows of the client cursor
Private Sub TestFind()
    Const FUNC_NAME     As String = "TestFind"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim rsServer        As ADODB.Recordset
    Dim rsClient        As ADODB.Recordset
    Dim vFilter         As Variant
    Dim vSort           As Variant
    Dim vCase           As Variant
    Dim dblStart        As Double

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("find", "CREATE TABLE f (id INTEGER PRIMARY KEY, Code VARCHAR(20), Name VARCHAR(100), Amount INTEGER);" & _
        "WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i + 1 FROM n WHERE i < 3000) " & _
        "INSERT INTO f SELECT i, 'C' || i, CASE WHEN i % 5 = 0 THEN NULL ELSE 'Иван ' || (i * 37 % 100) END, i % 17 FROM n")
    Set cn = pvOpenConnection(sFile)
    Set rsServer = pvOpenFilterTable(cn, adUseServer, adLockOptimistic)
    Set rsClient = pvOpenFilterTable(cn, adUseClient, adLockBatchOptimistic)
    '--- rows deleted on the server rowset are skipped, the client cursor drops them locally
    rsServer.Find "id = 7"
    rsServer.Delete
    rsServer.Find "id = 8", Start:=adBookmarkFirst
    rsServer.Delete
    rsClient.Find "id = 7"
    rsClient.Delete adAffectCurrent
    rsClient.Find "id = 8", Start:=adBookmarkFirst
    rsClient.Delete adAffectCurrent
    For Each vFilter In Array(vbNullString, "Amount < 10")
        For Each vSort In Array(vbNullString, "Name DESC, id")
            rsServer.Filter = IIf(LenB(vFilter) <> 0, vFilter, adFilterNone)
            rsClient.Filter = IIf(LenB(vFilter) <> 0, vFilter, adFilterNone)
            rsServer.Sort = vSort
            rsClient.Sort = vSort
            For Each vCase In Array("Name = 'иван 7'", "Name LIKE 'иван 1*'", "Name LIKE '*ан 9*'", "Amount >= 15", "Amount <> 3", "Code = 'C2999'", _
                    "Name = 'none'", "id = 9", "id > 2990")
                TraceLog "=== " & FUNC_NAME & " " & vFilter & " | " & vSort & " | " & vCase
                AssertEqual pvFindIds(rsClient, CStr(vCase)), pvFindIds(rsServer, CStr(vCase)), vFilter & " | " & vSort & " | " & vCase
            Next
        Next
    Next
    '--- a seek in SQL from the start row, not a walk of the rows
    rsServer.Filter = adFilterNone
    rsServer.Sort = vbNullString
    dblStart = Timer
    rsServer.MoveFirst
    rsServer.Find "Code = 'C2999'"
    TestLog "  find last row: " & Format$(Timer - dblStart, "0.000") & " s"
    AssertEqual 2999, rsServer!id.Value, "find last row"
    rsServer.Close
    rsClient.CancelBatch
    rsClient.Close
    cn.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

'--- ids found by a forward Find, two Finds of the next ones, a backward Find from the last row and a Find from a bookmark
Private Function pvFindIds(rs As ADODB.Recordset, sCriteria As String) As String
    Dim vBookmark       As Variant
    Dim lIdx            As Long

    rs.MoveFirst
    rs.Find sCriteria
    pvFindIds = pvGetFoundId(rs)
    For lIdx = 1 To 2
        If Not rs.EOF Then
            rs.Find sCriteria, SkipRecords:=1
            pvFindIds = pvFindIds & "," & pvGetFoundId(rs)
        End If
    Next
    rs.MoveLast
    rs.Find sCriteria, SearchDirection:=adSearchBackward
    pvFindIds = pvFindIds & "|" & pvGetFoundId(rs)
    If Not rs.BOF Then
        rs.Find sCriteria, SkipRecords:=1, SearchDirection:=adSearchBackward
        pvFindIds = pvFindIds & "," & pvGetFoundId(rs)
    End If
    rs.MoveFirst
    rs.Move 5
    vBookmark = rs.Bookmark
    rs.MoveLast
    rs.Find sCriteria, Start:=vBookmark
    pvFindIds = pvFindIds & "|" & pvGetFoundId(rs)
End Function

Private Function pvGetFoundId(rs As ADODB.Recordset) As String
    If rs.EOF Then
        pvGetFoundId = "EOF"
    ElseIf rs.BOF Then
        pvGetFoundId = "BOF"
    Else
        pvGetFoundId = rs!id.Value
    End If
End Function

Private Sub TestChapterValues()
    Const FUNC_NAME     As String = "TestChapterValues"
    Dim sSql            As String
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim rs              As ADODB.Recordset
    Dim rsServer        As ADODB.Recordset
    Dim rsClient        As ADODB.Recordset
    Dim vNames          As Variant
    Dim lIdx            As Long
    Dim lCount          As Long

    On Error GoTo EH
    TestBegin FUNC_NAME
    sSql = "CREATE TABLE f (id INTEGER PRIMARY KEY, Code VARCHAR(20), Name VARCHAR(100), Note TEXT, Amount REAL, Created DATETIME, Flag BIT);" & _
        "WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i + 1 FROM n WHERE i < 3000) " & _
        "INSERT INTO f SELECT i, 'c' || i, 'name ' || (i * 7919 % 3000), CASE WHEN i % 7 = 0 THEN NULL " & _
        "ELSE 'note ' || i || ' ' || substr('абвгдежзийклмнопрстуфхцчшщъьюя', 1, i % 30) END, i * 1.5, " & _
        "date('2020-01-01', '+' || (i % 400) || ' days'), i % 2 FROM n"
    sFile = pvCreateDb("chapter", sSql)
    Set cn = SqliteOpenConnection("Data Source=""" & sFile & """;Cursor Cache Rows=200")
    TraceLog "=== " & FUNC_NAME
    Set rs = pvOpenFilterTable(cn, adUseServer, adLockOptimistic)
    Set rsServer = rs.Clone()
    rsServer.Filter = "Name LIKE '*1*'"
    rsServer.Sort = "Name"
    rsServer.CacheSize = 1
    Set rsClient = pvOpenFilterTable(cn, adUseClient, adLockReadOnly)
    rsClient.Filter = "Name LIKE '*1*'"
    rsClient.Sort = "Name"
    '--- rows loaded with the Name column only are read again for the other columns
    rsServer.MoveFirst
    vNames = rsServer.GetRows(adGetRowsRest, , "Name")
    AssertEqual rsClient.RecordCount & "|" & rsClient!Name.Value, (UBound(vNames, 2) + 1) & "|" & vNames(0, 0), "Name only GetRows"
    AssertEqual vbNullString, pvCompareRows(rsClient, rsServer), "filtered and sorted rows"
    '--- after loads with Name read only Amount is not converted, it is read with the row after the UPDATE
    rs.MoveFirst
    For lIdx = 1 To 400
        AssertEqual "name " & (lIdx * 7919 Mod 3000), rs!Name.Value, "Name only row " & lIdx
        rs.MoveNext
    Next
    AssertEqual "name " & (401& * 7919 Mod 3000), rs!Name.Value, "Name only row 401"
    cn.Execute "UPDATE f SET Amount = 12345 WHERE id = 401", , adExecuteNoRecords
    AssertEqual 12345, rs!Amount.Value, "column dropped from the loads"
    TraceLog "=== " & FUNC_NAME & " edits"
    rsServer.MoveFirst
    Do While Not rsServer.EOF
        lCount = lCount + 1
        If lCount Mod 10 = 0 Then
            rsServer!Note.Value = "edited " & rsServer!id.Value
            rsServer!Amount.Value = -rsServer!Amount.Value
            rsServer.Update
        End If
        rsServer.MoveNext
    Loop
    rsClient.Close
    Set rsClient = pvOpenFilterTable(cn, adUseClient, adLockReadOnly)
    rsClient.Filter = "Name LIKE '*1*'"
    rsClient.Sort = "Name"
    AssertEqual vbNullString, pvCompareRows(rsClient, rsServer), "rows after edits"
    TraceLog "=== " & FUNC_NAME & " backwards"
    AssertEqual vbNullString, pvCompareRows(rsClient, rsServer, Backwards:=True), "rows read backwards"
    rsClient.Close
    rsServer.Close
    rs.Close
    cn.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

'--- first row whose field values differ between two recordsets, empty when all rows match
Private Function pvCompareRows(rsExpected As ADODB.Recordset, rsActual As ADODB.Recordset, Optional ByVal Backwards As Boolean) As String
    Dim lRow            As Long
    Dim sExpected       As String
    Dim sActual         As String

    If Backwards Then
        rsExpected.MoveLast
        rsActual.MoveLast
    Else
        rsExpected.MoveFirst
        rsActual.MoveFirst
    End If
    Do While Not (rsExpected.EOF Or rsExpected.BOF)
        lRow = lRow + 1
        If rsActual.EOF Or rsActual.BOF Then
            pvCompareRows = "row " & lRow & " missing"
            Exit Function
        End If
        sExpected = pvGetRowText(rsExpected)
        sActual = pvGetRowText(rsActual)
        If sExpected <> sActual Then
            pvCompareRows = "row " & lRow & ": " & sExpected & " <> " & sActual
            Exit Function
        End If
        If Backwards Then
            rsExpected.MovePrevious
            rsActual.MovePrevious
        Else
            rsExpected.MoveNext
            rsActual.MoveNext
        End If
    Loop
    If Not (rsActual.EOF Or rsActual.BOF) Then
        pvCompareRows = "extra row " & lRow + 1
    End If
End Function

Private Function pvGetRowText(rs As ADODB.Recordset) As String
    Dim oField          As ADODB.Field

    For Each oField In rs.Fields
        If IsNull(oField.Value) Then
            pvGetRowText = pvGetRowText & "|<null>"
        Else
            pvGetRowText = pvGetRowText & "|" & oField.Value
        End If
    Next
End Function

'--- GUID columns (UNIQUEIDENTIFIER, GUID) are adGUID over 16-byte blobs in SQL Server's binary(16) order or GUID text of older
'--- databases, written as blobs by the server cursor, the client cursor and adGUID parameters
Private Sub TestGuidColumns()
    Const FUNC_NAME     As String = "TestGuidColumns"
    Const STR_GUID1     As String = "{00112233-4455-6677-8899-AABBCCDDEEFF}"
    Const STR_GUID2     As String = "{10000000-0000-0000-0000-000000000002}"
    Const STR_GUID3     As String = "{20000000-0000-0000-0000-000000000003}"
    Const STR_GUID4     As String = "{30000000-0000-0000-0000-000000000004}"
    Const STR_GUID5     As String = "{50000000-0000-0000-0000-000000000005}"
    Const STR_GUID6     As String = "{60000000-0000-0000-0000-000000000006}"
    Dim sSql            As String
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim rs              As ADODB.Recordset
    Dim cmd             As ADODB.Command

    On Error GoTo EH
    TestBegin FUNC_NAME
    sSql = "CREATE TABLE g (id INTEGER PRIMARY KEY, Uid UNIQUEIDENTIFIER, Ref GUID, Name VARCHAR(20));" & _
        "CREATE UNIQUE INDEX g_uid ON g (Uid);" & _
        "INSERT INTO g VALUES (1, osq_guid('" & STR_GUID1 & "'), NULL, 'blob');" & _
        "INSERT INTO g VALUES (2, '" & STR_GUID2 & "', osq_guid('" & STR_GUID1 & "'), 'text');" & _
        "INSERT INTO g VALUES (3, '" & LCase$(Mid$(STR_GUID3, 2, 36)) & "', NULL, 'bare text')"
    sFile = pvCreateDb("guid", sSql)
    Set cn = pvOpenConnection(sFile)
    '--- SQL functions
    AssertEqual "33221100554477668899AABBCCDDEEFF", pvQueryValue(cn, "SELECT hex(Uid) FROM g WHERE id = 1"), "blob bytes"
    AssertEqual STR_GUID1, pvQueryValue(cn, "SELECT osq_guid_str(Uid) FROM g WHERE id = 1"), "osq_guid_str of a blob"
    AssertEqual STR_GUID3, pvQueryValue(cn, "SELECT osq_guid_str(Uid) FROM g WHERE id = 3"), "osq_guid_str of text"
    AssertEqual Null, pvQueryValue(cn, "SELECT osq_guid('nope')"), "osq_guid of other text"
    AssertEqual True, InStr(pvSchemaInfo(cn, adSchemaColumns, "COLUMN_NAME", "DATA_TYPE", Array(Empty, Empty, "g")), "|Uid:72|") > 0, "schema DATA_TYPE"
    '--- server cursor
    TraceLog "=== " & FUNC_NAME & " server"
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseServer
    rs.Open "g", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
    pvAssertField rs!Uid, adGUID, 16
    pvAssertField rs!Ref, adGUID, 16
    AssertEqual STR_GUID1 & "|" & STR_GUID2 & "|" & STR_GUID3, pvFieldValues(rs, "Uid", 3), "server values"
    rs.Filter = "Uid = '" & STR_GUID1 & "'"
    AssertEqual "1", pvGetIds(rs), "filter on a blob"
    rs.Filter = "Uid = '" & LCase$(STR_GUID2) & "'"
    AssertEqual "2", pvGetIds(rs), "filter on {...} text"
    rs.Filter = "Uid <> '" & STR_GUID1 & "'"
    AssertEqual "2|3", pvGetIds(rs), "filter not equal"
    rs.Filter = "Ref = '" & STR_GUID1 & "'"
    AssertEqual "2", pvGetIds(rs), "filter on a GUID column"
    rs.Filter = "Uid LIKE '*AABB*'"
    AssertEqual "1", pvGetIds(rs), "filter like"
    AssertEqual True, LenB(pvFilterError(rs, "Uid = 'nope'")) <> 0, "filter on bad GUID text"
    rs.Filter = adFilterNone
    rs.MoveFirst
    rs.Find "Uid = '" & STR_GUID2 & "'"
    AssertEqual 2, rs!id.Value, "find"
    rs.Index = "g_uid"
    rs.Seek STR_GUID1, adSeekFirstEQ
    AssertEqual 1, rs!id.Value, "seek"
    rs.Index = vbNullString
    rs.AddNew
    rs!id.Value = 4
    rs!Uid.Value = STR_GUID4
    rs!Name.Value = "server add"
    rs.Update
    AssertEqual STR_GUID4, rs!Uid.Value, "added value"
    AssertEqual "blob 16", pvQueryValue(cn, "SELECT typeof(Uid) || ' ' || length(Uid) FROM g WHERE id = 4"), "added as a blob"
    rs.Filter = "id = 2"
    rs!Uid.Value = LCase$(STR_GUID2)
    rs.Update
    AssertEqual "blob", pvQueryValue(cn, "SELECT typeof(Uid) FROM g WHERE id = 2"), "edited as a blob"
    rs.Filter = adFilterNone
    cn.Execute "UPDATE g SET Uid = osq_guid(Uid) WHERE typeof(Uid) = 'text'"
    rs.Sort = "Uid"
    AssertEqual "2|3|4|1", pvGetIds(rs), "server sort by the bytes"
    rs.Close
    '--- client cursor
    TraceLog "=== " & FUNC_NAME & " client"
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT * FROM g", cn, adOpenStatic, adLockOptimistic, adCmdText
    pvAssertField rs!Uid, adGUID, 16
    rs.Sort = "Uid"
    TestLog "  client sort by Uid: " & pvGetIds(rs)
    rs.Sort = vbNullString
    rs.Filter = "Uid = '" & STR_GUID1 & "'"
    AssertEqual 1, rs.RecordCount, "client filter"
    rs!Uid.Value = STR_GUID6
    rs!Name.Value = "client edit"
    AssertEqual vbNullString, pvUpdateError(rs), "client update"
    AssertEqual "client edit " & STR_GUID6 & " blob", pvQueryValue(cn, "SELECT Name || ' ' || osq_guid_str(Uid) || ' ' || typeof(Uid) FROM g WHERE id = 1"), "client edited row"
    rs.Filter = adFilterNone
    rs.AddNew
    rs!id.Value = 5
    rs!Uid.Value = STR_GUID5
    rs!Name.Value = "client add"
    AssertEqual vbNullString, pvUpdateError(rs), "client add"
    AssertEqual "blob", pvQueryValue(cn, "SELECT typeof(Uid) FROM g WHERE id = 5"), "client added as a blob"
    rs.Close
    '--- adGUID parameters
    TraceLog "=== " & FUNC_NAME & " parameters"
    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = cn
    cmd.CommandText = "SELECT count(*) FROM g WHERE Ref = ?"
    cmd.Parameters.Append cmd.CreateParameter("p1", adGUID, adParamInput, , STR_GUID1)
    AssertEqual 1, cmd.Execute().Fields(0).Value, "adGUID parameter"
    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = cn
    cmd.CommandText = "UPDATE g SET Ref = ? WHERE id = 3"
    cmd.Parameters.Append cmd.CreateParameter("p1", adGUID, adParamInput, , STR_GUID5)
    cmd.Execute , , adExecuteNoRecords
    AssertEqual "blob", pvQueryValue(cn, "SELECT typeof(Ref) FROM g WHERE id = 3"), "adGUID parameter written as a blob"
    cn.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

'--- ids of the rows of rs from the first one, joined by |
Private Sub TestJournalMode()
    Const FUNC_NAME     As String = "TestJournalMode"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim sError          As String
    Dim cnRead          As ADODB.Connection

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("journal", "CREATE TABLE j (v INTEGER); INSERT INTO j VALUES (1)")
    pvDeleteFile sFile & "-wal"
    pvDeleteFile sFile & "-shm"
    TraceLog "=== " & FUNC_NAME
    '--- no JournalMode keeps the mode of the file
    Set cn = pvOpenConnection(sFile)
    AssertEqual "delete", pvQueryValue(cn, "PRAGMA journal_mode"), "default journal_mode"
    cn.Close
    '--- read-only skips it, the file stays in rollback mode
    Set cn = SqliteOpenConnection("Data Source=""" & sFile & """;Mode=Read;JournalMode=WAL")
    AssertEqual "delete", pvQueryValue(cn, "PRAGMA journal_mode"), "read-only journal_mode"
    cn.Close
    sError = pvOpenError("Data Source=""" & sFile & """;Journal Mode=fast")
    AssertTrue InStr(sError, "Journal Mode") > 0, "invalid Journal Mode: " & sError
    sError = pvOpenError("Data Source=""" & sFile & """;JournalMode='WAL|OFF'")
    AssertTrue InStr(sError, "Journal Mode") > 0, "invalid Journal Mode list: " & sError
    '--- WAL: a commit does not wait for an open read transaction, which keeps its snapshot
    Set cn = SqliteOpenConnection("Data Source=""" & sFile & """;journal mode = 'wal';Busy Timeout=0.5")
    AssertEqual "wal", pvQueryValue(cn, "PRAGMA journal_mode"), "WAL journal_mode"
    Set cnRead = pvOpenConnection(sFile, ReadOnly:=True)
    AssertEqual "wal", pvQueryValue(cnRead, "PRAGMA journal_mode"), "WAL stays in the file"
    cnRead.BeginTrans
    AssertEqual "1", pvQueryValue(cnRead, "SELECT group_concat(v) FROM j") & vbNullString, "reader before commit"
    cn.Execute "INSERT INTO j VALUES (2); UPDATE j SET v = v * 10", , adExecuteNoRecords
    AssertEqual "1", pvQueryValue(cnRead, "SELECT group_concat(v) FROM j") & vbNullString, "reader snapshot after commit"
    cnRead.CommitTrans
    AssertEqual "10,20", pvQueryValue(cnRead, "SELECT group_concat(v) FROM (SELECT v FROM j ORDER BY v)") & vbNullString, "reader after its transaction"
    AssertTrue LenB(Dir$(sFile & "-wal")) <> 0, "-wal file exists"
    cnRead.Close
    cn.Close
    '--- DELETE turns it back
    Set cn = SqliteOpenConnection("Data Source=""" & sFile & """;JournalMode=Delete")
    AssertEqual "delete", pvQueryValue(cn, "PRAGMA journal_mode"), "back to delete"
    cn.Close
    AssertTrue LenB(Dir$(sFile & "-wal")) = 0, "-wal file removed"
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

'--- Page Size of a new file, 8192 by default with RC6Compat as RC6 makes them, an existing file keeps its own
Private Sub TestPageSize()
    Const FUNC_NAME     As String = "TestPageSize"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim sError          As String

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("pagesize")
    TraceLog "=== " & FUNC_NAME
    AssertEqual "4096", pvMeasureNewPageSize(sFile, vbNullString), "default page_size"
    AssertEqual "8192", pvMeasureNewPageSize(sFile, ";RC6Compat=True"), "RC6Compat page_size"
    AssertEqual "4096", pvMeasureNewPageSize(sFile, ";RC6 Compat=True;Page Size=4096"), "RC6Compat with Page Size"
    AssertEqual "16384", pvMeasureNewPageSize(sFile, ";page_size=16384"), "Page Size"
    AssertEqual "8192|wal", pvMeasureNewPageSize(sFile, ";RC6Compat=True;Journal Mode=WAL", WithJournalMode:=True), "RC6Compat with WAL"
    AssertEqual "4096", pvMeasureNewPageSize(sFile, ";RC6Compat=True;Password=secret"), "RC6Compat with Password"
    '--- a file made with the default page size keeps it, VACUUM too
    AssertEqual "4096", pvMeasureNewPageSize(sFile, vbNullString), "default page_size again"
    Set cn = SqliteOpenConnection("Data Source=""" & sFile & """;RC6Compat=True")
    cn.Execute "VACUUM", , adExecuteNoRecords
    AssertEqual "4096", pvQueryValue(cn, "PRAGMA page_size") & vbNullString, "existing file with RC6Compat"
    cn.Close
    sError = pvOpenError("Data Source=""" & sFile & """;Page Size=1000")
    AssertTrue InStr(sError, "Page Size") > 0, "invalid Page Size: " & sError
    sError = pvOpenError("Data Source=""" & sFile & """;Page Size=8192;Password=secret")
    AssertTrue InStr(sError, "Page Size") > 0, "Page Size with Password: " & sError
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

'--- hDB shares the sqlite3* of another connection or of other code, the last of our owners closes only ours
Private Sub TestDbHandle()
    Const FUNC_NAME     As String = "TestDbHandle"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim vHandle         As Variant
    Dim cnShared        As ADODB.Connection
    Dim rs              As ADODB.Recordset
    Dim rsShared        As ADODB.Recordset
    Dim sError          As String
    Dim baFile()        As Byte
    Dim hDb             As LongPtr

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("dbhandle", "CREATE TABLE h (id INTEGER PRIMARY KEY, Name TEXT);" & _
        "INSERT INTO h (Name) VALUES ('beta one'), ('Alpha two'), ('gamma beta'), ('delta')")
    TraceLog "=== " & FUNC_NAME
    Set cn = pvOpenConnection(sFile)
    vHandle = cn.Properties("Database Handle").Value
    AssertTrue vHandle <> 0, "hDB " & vHandle
    Set cnShared = SqliteOpenConnection("Database Handle=" & vHandle)
    AssertEqual vHandle, cnShared.Properties("Database Handle").Value, "shared Database Handle"
    AssertEqual sFile, cnShared.Properties("Data Source Name").Value, "shared Data Source Name"
    AssertEqual False, cnShared.Properties("Read-Only Data Source").Value, "shared Read-Only Data Source"
    '--- one SQLite connection: the transaction of one is the other's
    cnShared.BeginTrans
    cnShared.Execute "INSERT INTO h (Name) VALUES ('epsilon beta')", , adExecuteNoRecords
    AssertEqual 5, pvQueryValue(cn, "SELECT count(*) FROM h"), "owner sees the uncommitted row"
    cnShared.CommitTrans
    '--- the temp FTS indexes of both live on the same handle without colliding
    Set rs = pvOpenSharedFts(cn, "Name LIKE 'MATCH(beta)'", vbNullString)
    Set rsShared = pvOpenSharedFts(cnShared, "Name LIKE 'MATCH(beta)'", "Name")
    AssertEqual 3, rs.RecordCount, "owner FTS rows"
    AssertEqual 3, rsShared.RecordCount, "shared FTS rows"
    AssertEqual "beta one", rsShared!Name.Value, "shared sorted first row"
    '--- the owner closes first, the handle stays open for the other one
    rs.Close
    cn.Close
    AssertEqual 5, pvQueryValue(cnShared, "SELECT count(*) FROM h"), "shared after the owner closed"
    rsShared.Requery
    AssertEqual 3, rsShared.RecordCount, "shared FTS rows after the owner closed"
    rsShared.Close
    cnShared.Close
    '--- a read-only handle makes a read-only connection
    Set cn = pvOpenConnection(sFile, ReadOnly:=True)
    Set cnShared = SqliteOpenConnection("hDB=" & cn.Properties("Database Handle").Value)
    AssertEqual True, cnShared.Properties("Read-Only Data Source").Value, "shared read-only handle"
    cnShared.Close
    cn.Close
    '--- a handle of other code gets the SQL functions while shared and is never closed by us
    baFile = ToUtf8Array(sFile)
    AssertEqual SQLITE_OK, stub_sqlite3_open_v2(VarPtr(baFile(0)), VarPtr(hDb), SQLITE_OPEN_READWRITE, 0), "foreign open"
    Set cnShared = SqliteOpenConnection("hDB=&H" & Hex$(hDb))
    Set rsShared = pvOpenSharedFts(cnShared, "Name LIKE 'MATCH(beta)'", "Name DESC")
    AssertEqual "gamma beta", rsShared!Name.Value, "foreign sorted first row"
    rsShared.Close
    cnShared.Close
    Set cnShared = SqliteOpenConnection("hDB=0x" & Hex$(hDb))
    AssertEqual hDb, cnShared.Properties("Database Handle").Value, "hDB in C hex"
    cnShared.Close
    AssertEqual 0, SqliteQueryValue(hDb, "SELECT count(*) FROM temp.sqlite_master"), "foreign temp objects left"
    AssertEqual 0, SqliteQueryValue(hDb, "SELECT count(*) FROM pragma_function_list WHERE name LIKE 'osq%'"), "foreign functions left"
    AssertEqual 5, SqliteQueryValue(hDb, "SELECT count(*) FROM h"), "foreign handle still open"
    AssertEqual SQLITE_OK, stub_sqlite3_close(hDb), "foreign close without our statements"
    sError = pvOpenError("hDB=0")
    AssertTrue InStr(sError, "hDB") > 0, "hDB=0: " & sError
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

'--- a temp table named #... or any table opened with Drop Table On Release goes away with the last rowset on it, its FTS tables too
Private Sub TestDropOnRelease()
    Const FUNC_NAME     As String = "TestDropOnRelease"
    Const STR_REP_SQL   As String = "SELECT count(*) FROM sqlite_temp_master WHERE name LIKE '#rep%' OR name LIKE 'osq_fts%'"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim cmd             As ADODB.Command
    Dim oProp           As ADODB.Property
    Dim rs              As ADODB.Recordset
    Dim rsSecond        As ADODB.Recordset
    Dim rsReader        As ADODB.Recordset
    Dim cnShared        As ADODB.Connection

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("droptable", "CREATE TABLE t (id INTEGER PRIMARY KEY, Name TEXT);INSERT INTO t (Name) VALUES ('a'), ('b');" & _
        "CREATE TABLE ""#keep"" (id INTEGER PRIMARY KEY, Name TEXT);CREATE TABLE dropme (id INTEGER PRIMARY KEY, Name TEXT);" & _
        "CREATE VIRTUAL TABLE dropme_fts USING fts4(Name, content=dropme)")
    TraceLog "=== " & FUNC_NAME
    Set cn = pvOpenConnection(sFile)
    '--- ADO fills Command.Properties from GetPropertyInfo(ROWSETALL), the provider-specific property included
    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = cn
    AssertTrue cmd.Properties.Count > 80, "Command.Properties " & cmd.Properties.Count
    AssertEqual False, cmd.Properties("Drop Table On Release").Value, "Drop Table On Release default"
    For Each oProp In cn.Properties
        AssertTrue oProp.Name <> "Drop Table On Release", "no rowset property in Connection.Properties"
    Next
    '--- two rowsets on a #table, the second one keeps it
    cn.Execute "CREATE TEMP TABLE ""#rep"" (id INTEGER PRIMARY KEY, Name TEXT, Memo TEXT);" & _
        "INSERT INTO ""#rep"" (Name, Memo) VALUES ('one', 'beta one'), ('two', 'alpha two'), ('three', 'gamma beta');" & _
        "CREATE VIRTUAL TABLE temp.""#rep_fts"" USING fts4(Name, content=""#rep"")", , adExecuteNoRecords
    Set rs = pvOpenTable(cn, "#rep")
    Set rsSecond = pvOpenTable(cn, "#rep")
    rs.Filter = "Memo LIKE 'MATCH(beta)'"
    AssertEqual 2, rs.RecordCount, "FTS filter on #rep"
    AssertTrue pvQueryValue(cn, "SELECT count(*) FROM sqlite_temp_master WHERE name LIKE 'osq_fts%' AND type = 'table'") > 0, "temp FTS index built"
    Set rs = Nothing
    AssertEqual 1, pvQueryValue(cn, "SELECT count(*) FROM sqlite_temp_master WHERE name = '#rep'"), "#rep kept by the second rowset"
    Set rsSecond = Nothing
    AssertEqual 0, pvQueryValue(cn, STR_REP_SQL), "#rep, #rep_fts and the temp FTS index dropped"
    '--- a statement still reading blocks the drop, the next rowset going away retries it
    cn.Execute "CREATE TEMP TABLE ""#blocked"" (id INTEGER PRIMARY KEY)", , adExecuteNoRecords
    Set rs = pvOpenTable(cn, "#blocked")
    Set rsReader = cn.Execute("SELECT * FROM t")
    Set rs = Nothing
    AssertEqual 1, pvQueryValue(cn, "SELECT count(*) FROM sqlite_temp_master WHERE name = '#blocked'"), "#blocked while a statement reads"
    rsReader.Close
    Set rsReader = Nothing
    AssertEqual 0, pvQueryValue(cn, "SELECT count(*) FROM sqlite_temp_master WHERE name = '#blocked'"), "#blocked dropped on the retry"
    '--- other tables only with the property, a #table outside temp is no temp table
    cn.Execute "CREATE TEMP TABLE plain (id INTEGER PRIMARY KEY)", , adExecuteNoRecords
    Set rs = pvOpenTable(cn, "plain")
    Set rs = Nothing
    AssertEqual 1, pvQueryValue(cn, "SELECT count(*) FROM sqlite_temp_master WHERE name = 'plain'"), "plain temp table kept"
    Set rs = pvOpenTable(cn, "plain", DropTable:=True)
    AssertEqual True, rs.Properties("Drop Table On Release").Value, "Drop Table On Release on the rowset"
    Set rs = Nothing
    AssertEqual 0, pvQueryValue(cn, "SELECT count(*) FROM sqlite_temp_master WHERE name = 'plain'"), "plain dropped with the property"
    Set rs = pvOpenTable(cn, "#keep")
    Set rs = Nothing
    AssertEqual 1, pvQueryValue(cn, "SELECT count(*) FROM sqlite_master WHERE name = '#keep'"), "#keep in main kept"
    Set rs = pvOpenTable(cn, "dropme", DropTable:=True)
    Set rs = Nothing
    AssertEqual 0, pvQueryValue(cn, "SELECT count(*) FROM sqlite_master WHERE name LIKE 'dropme%'"), "main table and its FTS dropped with the property"
    AssertEqual 2, pvQueryValue(cn, "SELECT count(*) FROM t"), "other main table untouched"
    '--- the owners are counted on the handle, a rowset of another connection on it keeps the table
    Set cnShared = SqliteOpenConnection("hDB=" & cn.Properties("Database Handle").Value)
    cn.Execute "CREATE TEMP TABLE ""#shared"" (id INTEGER PRIMARY KEY, Name TEXT);INSERT INTO ""#shared"" (Name) VALUES ('beta'), ('alpha')", , adExecuteNoRecords
    Set rs = pvOpenTable(cn, "#shared")
    Set rsSecond = pvOpenTable(cnShared, "#shared")
    rsSecond.Filter = "Name LIKE 'MATCH(beta)'"
    AssertEqual 1, rsSecond.RecordCount, "FTS filter on the shared connection"
    Set rsSecond = Nothing
    AssertEqual 1, pvQueryValue(cn, "SELECT count(*) FROM sqlite_temp_master WHERE name = '#shared'"), "#shared kept by the rowset of the other connection"
    Set rs = Nothing
    AssertEqual 0, pvQueryValue(cn, "SELECT count(*) FROM sqlite_temp_master WHERE name = '#shared' OR name LIKE 'osq_fts%'"), "#shared and the FTS index of the other connection dropped"
    cnShared.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Function pvOpenTable(cn As ADODB.Connection, sTable As String, Optional ByVal DropTable As Boolean) As ADODB.Recordset
    Set pvOpenTable = New ADODB.Recordset
    pvOpenTable.CursorLocation = adUseServer
    Set pvOpenTable.ActiveConnection = cn
    If DropTable Then
        pvOpenTable.Properties("Drop Table On Release").Value = True
    End If
    pvOpenTable.Open sTable, , adOpenKeyset, adLockOptimistic, adCmdTableDirect
End Function


'--- a typelib void * (As Any) gets the address of the variable for Strings (no ANSI copy as with Declare) and Variants
'--- SHORTDATE columns are adDBDate and TIME columns adDBTime, written as yyyy-mm-dd and hh:nn:ss text
Private Sub TestDateTimeTypes()
    Const FUNC_NAME     As String = "TestDateTimeTypes"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim rs              As ADODB.Recordset
    Dim sInfo           As String
    Dim cmd             As ADODB.Command

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("datetypes", "CREATE TABLE t (id INTEGER PRIMARY KEY, d SHORTDATE, tm TIME, dt DATETIME, ts TIMESTAMP);" & _
        "INSERT INTO t VALUES (1, '2024-01-02', '13:14:15', '2024-01-02 13:14:15', '2024-01-02 13:14:15')," & _
        "(2, '2024-03-04 10:00:00', '2024-03-04 08:09:10', NULL, NULL), (3, 45000.5, 0.75, NULL, NULL)")
    TraceLog "=== " & FUNC_NAME
    Set cn = pvOpenConnection(sFile)
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseServer
    rs.Open "t", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
    pvAssertField rs.Fields("d"), adDBDate, 6
    pvAssertField rs.Fields("tm"), adDBTime, 6
    pvAssertField rs.Fields("dt"), adDate, 8
    pvAssertField rs.Fields("ts"), adDate, 8
    AssertEqual DateSerial(2024, 1, 2), rs!d.Value, "d of row 1"
    AssertEqual TimeSerial(13, 14, 15), rs!tm.Value, "tm of row 1"
    AssertEqual DateSerial(2024, 1, 2) + TimeSerial(13, 14, 15), rs!dt.Value, "dt of row 1"
    rs.MoveNext
    AssertEqual DateSerial(2024, 3, 4), rs!d.Value, "d of datetime text"
    AssertEqual TimeSerial(8, 9, 10), rs!tm.Value, "tm of datetime text"
    rs.MoveNext
    AssertEqual DateSerial(2023, 3, 15), rs!d.Value, "d of a date serial"
    AssertEqual TimeSerial(18, 0, 0), rs!tm.Value, "tm of a date serial"
    '--- server-side writes store the text of the column type
    rs.AddNew
    rs!id.Value = 4
    rs!d.Value = DateSerial(2025, 5, 6) + TimeSerial(7, 8, 9)
    rs!tm.Value = DateSerial(2025, 5, 6) + TimeSerial(7, 8, 9)
    rs!dt.Value = DateSerial(2025, 5, 6) + TimeSerial(7, 8, 9)
    rs.Update
    AssertEqual "2025-05-06|07:08:09|2025-05-06 07:08:09", pvQueryValue(cn, "SELECT d || '|' || tm || '|' || dt FROM t WHERE id = 4"), "stored text of AddNew"
    AssertEqual DateSerial(2025, 5, 6), rs!d.Value, "d after AddNew"
    AssertEqual TimeSerial(7, 8, 9), rs!tm.Value, "tm after AddNew"
    rs.MoveFirst
    rs!d.Value = DateSerial(2024, 1, 3)
    rs!tm.Value = TimeSerial(23, 59, 58)
    rs.Update
    AssertEqual "2024-01-03|23:59:58", pvQueryValue(cn, "SELECT d || '|' || tm FROM t WHERE id = 1"), "stored text of Update"
    '--- filters and Find compare with the same text
    rs.Filter = "d = #2025-05-06#"
    AssertEqual 1, rs.RecordCount, "Filter on d"
    rs.Filter = adFilterNone
    rs.MoveFirst
    rs.Find "tm = #23:59:58#"
    AssertTrue Not rs.EOF, "Find on tm"
    rs.Close
    '--- adDBDate and adDBTime parameters
    Set cmd = New ADODB.Command
    Set cmd.ActiveConnection = cn
    cmd.CommandText = "SELECT count(*) FROM t WHERE d = ? AND tm = ?"
    cmd.Parameters.Append cmd.CreateParameter("d", adDBDate, adParamInput, , DateSerial(2024, 1, 3))
    cmd.Parameters.Append cmd.CreateParameter("tm", adDBTime, adParamInput, , TimeSerial(23, 59, 58))
    Set rs = cmd.Execute
    AssertEqual 1, rs.Fields(0).Value, "adDBDate and adDBTime parameters"
    rs.Close
    '--- client-side writes go through the same parameters
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT * FROM t WHERE id = 4", cn, adOpenStatic, adLockOptimistic
    pvAssertField rs.Fields("d"), adDBDate, 6
    pvAssertField rs.Fields("tm"), adDBTime, 6
    rs!d.Value = DateSerial(2025, 12, 31)
    rs!tm.Value = TimeSerial(1, 2, 3)
    rs.Update
    rs.Close
    AssertEqual "2025-12-31|01:02:03", pvQueryValue(cn, "SELECT d || '|' || tm FROM t WHERE id = 4"), "stored text of a client-side Update"
    sInfo = pvSchemaInfo(cn, adSchemaColumns, "COLUMN_NAME", "DATA_TYPE", Restrictions:=Array(Empty, Empty, "t"))
    AssertTrue InStr(sInfo, "|d:133|tm:134|dt:7|ts:7") > 0, "schema columns " & sInfo
    cn.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

'--- RC6Compat: every column is writable in client-side recordsets, untyped columns take the type of their first value
'--- (Double numbers, short text so Find/Filter/Sort work), adVariant when there is none
Private Sub TestRc6CompatColumns()
    Const FUNC_NAME     As String = "TestRc6CompatColumns"
    Const STR_MIXED_SQL As String = "SELECT 1 AS n, 1.5 AS r UNION ALL SELECT 'Z', 'Z' UNION ALL SELECT '12', '1e3' UNION ALL SELECT 2.75, x'00' UNION ALL SELECT 5000000000, 5000000000"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim rs              As ADODB.Recordset
    Dim vRows           As Variant

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("rc6columns", "CREATE TABLE t (id INTEGER PRIMARY KEY, name TEXT, qty REAL);INSERT INTO t VALUES (1, 'a', 1), (2, 'b', 2);" & _
        "CREATE TABLE u (a, b)")
    TraceLog "=== " & FUNC_NAME
    Set cn = SqliteOpenConnection("Data Source=""" & sFile & """;RC6Compat=True")
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT id, name, qty, 0.0 AS Quantity, '' AS Lot, NULL AS Discount, -1 AS IsService, (SELECT count(*) FROM t) AS Cnt FROM t", cn, adOpenStatic, adLockBatchOptimistic
    pvAssertField rs.Fields("name"), adLongVarWChar, -1
    pvAssertField rs.Fields("Quantity"), adDouble, 8
    pvAssertField rs.Fields("Lot"), adVarWChar, 4000
    pvAssertField rs.Fields("Discount"), adVariant, 16
    pvAssertField rs.Fields("Cnt"), adDouble, 8
    AssertEqual vbDouble & " " & vbString & " " & vbNull & " " & vbDouble & " " & vbDouble, VarType(rs!Quantity.Value) & " " & VarType(rs!Lot.Value) & " " & _
        VarType(rs!Discount.Value) & " " & VarType(rs!IsService.Value) & " " & VarType(rs!Cnt.Value), "value types of the expressions"
    AssertTrue (rs!Quantity.Attributes And adFldUnknownUpdatable) <> 0, "Quantity is updatable"
    rs!Quantity.Value = 2.5
    rs!Discount.Value = 1.5
    rs!Lot.Value = "x"
    rs.Update
    AssertEqual vbDouble, VarType(rs!Discount.Value), "Discount after a Double is set"
    '--- the cursor engine writes the base columns only, a TEXT value comes as a storage object
    rs.MoveNext
    rs!Name.Value = "b" & ChrW$(1078)
    rs!Quantity.Value = 7
    rs.Update
    rs.UpdateBatch
    AssertEqual "a,b" & ChrW$(1078), pvQueryValue(cn, "SELECT group_concat(name) FROM t"), "UpdateBatch of base and expression columns"
    AssertEqual 7, rs!Quantity.Value, "Quantity after UpdateBatch"
    '--- the cursor engine finds, filters and sorts typed expressions
    rs.MoveFirst
    rs.Find "Quantity = 7"
    AssertEqual 2, rs!id.Value, "Find on an expression"
    rs.Filter = "Cnt = 2 AND Lot = 'x'"
    AssertEqual 1, rs.RecordCount, "Filter on expressions"
    rs.Filter = adFilterNone
    rs.Sort = "Quantity DESC"
    rs.MoveFirst
    AssertEqual 2, rs!id.Value, "Sort on an expression"
    rs.Sort = vbNullString
    rs.Close
    rs.Open "SELECT NULL AS Discount, 1 AS n FROM t WHERE 0", cn, adOpenStatic, adLockBatchOptimistic
    Set rs.ActiveConnection = Nothing
    rs.AddNew
    rs!Discount.Value = 1.5
    rs.Update
    AssertEqual vbDouble, VarType(rs!Discount.Value), "Discount of an empty result"
    rs.Close
    '--- server-side forward-only
    Set rs = cn.Execute("SELECT -1 AS x, count(*) AS c, 1.5 AS r, 'a' AS s, 5000000000 AS big FROM t")
    pvAssertField rs.Fields("x"), adDouble, 8
    pvAssertField rs.Fields("big"), adDouble, 8
    AssertEqual vbDouble & " " & vbDouble & " " & vbDouble & " " & vbString & " " & vbDouble & " 5000000000", VarType(rs!x.Value) & " " & VarType(rs!c.Value) & " " & _
        VarType(rs!r.Value) & " " & VarType(rs!s.Value) & " " & VarType(rs!big.Value) & " " & rs!big.Value, "server-side value types"
    rs.Close
    '--- untyped table columns store the type of each value, filters compare ADO's number literals as numbers
    Set rs = New ADODB.Recordset
    rs.Open "u", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
    pvAssertField rs.Fields("a"), adVariant, 16
    rs.AddNew
    rs!a.Value = 5
    rs!b.Value = "x"
    rs.Update
    rs.AddNew
    rs!a.Value = "5"
    rs!b.Value = "5"
    rs.Update
    AssertEqual "integer text,text text", pvQueryValue(cn, "SELECT group_concat(typeof(a) || ' ' || typeof(b)) FROM u"), "stored types of untyped columns"
    rs.Filter = "a = 5"
    AssertEqual 2, rs.RecordCount, "Filter on a variant column matches the number and the text"
    rs.Filter = "a <> 5"
    AssertEqual 0, rs.RecordCount, "Filter <> on a variant column"
    rs.Filter = "a < 6"
    AssertEqual 1, rs.RecordCount, "Filter < on a variant column compares numbers"
    rs.Close
    rs.Open "u", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
    pvAssertField rs.Fields("a"), adDouble, 8
    pvAssertField rs.Fields("b"), adVarWChar, 4000
    rs.Close
    '--- values the type of the first one cannot hold read as NULL
    Set rs = cn.Execute(STR_MIXED_SQL)
    pvAssertField rs.Fields("n"), adDouble, 8
    pvAssertField rs.Fields("r"), adDouble, 8
    vRows = rs.GetRows()
    rs.Close
    AssertEqual "1|N|12|2.75|5000000000", pvJoinColumn(vRows, 0), "numbers of mixed values"
    AssertEqual "1.5|N|1000|N|5000000000", pvJoinColumn(vRows, 1), "reals of mixed values"
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open STR_MIXED_SQL, cn, adOpenStatic, adLockReadOnly
    AssertEqual "1|N|12|2.75|5000000000", pvJoinColumn(rs.GetRows(), 0), "client-side numbers of mixed values"
    rs.Close
    '--- PRAGMA columns have no declared type either
    Set rs = cn.Execute("PRAGMA table_info(t)")
    pvAssertField rs.Fields("cid"), adDouble, 8
    pvAssertField rs.Fields("name"), adVarWChar, 4000
    pvAssertField rs.Fields("pk"), adDouble, 8
    rs.Close
    cn.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

'--- the values of column lCol of GetRows joined by |, N for NULL, numbers in invariant format
Private Function pvJoinColumn(vRows As Variant, ByVal lCol As Long) As String
    Dim lRow            As Long

    For lRow = 0 To UBound(vRows, 2)
        If lRow > 0 Then
            pvJoinColumn = pvJoinColumn & "|"
        End If
        If IsNull(vRows(lCol, lRow)) Then
            pvJoinColumn = pvJoinColumn & "N"
        Else
            pvJoinColumn = pvJoinColumn & Trim$(Str$(vRows(lCol, lRow)))
        End If
    Next
End Function
'--- RC6Compat=True answers as RC6's cConnection (values recorded from RC6 with locale-neutral results), off by default
Private Sub TestRc6Compat()
    Const FUNC_NAME     As String = "TestRc6Compat"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim vCases          As Variant
    Dim lIdx            As Long
    Dim sError          As String
    Dim cnShared        As ADODB.Connection
    Dim rs              As ADODB.Recordset

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("rc6compat", "CREATE TABLE n (v TEXT COLLATE NOCASE UNIQUE)")
    TraceLog "=== " & FUNC_NAME
    '--- off: the builtins of SQLite
    Set cn = pvOpenConnection(sFile)
    AssertEqual "real 3.0", pvEvalExpr(cn, "round(2.5)"), "builtin round"
    AssertEqual "integer 0", pvEvalExpr(cn, "char(1046) = char(1078) COLLATE NOCASE"), "builtin NOCASE"
    AssertEqual 0, pvQueryValue(cn, "SELECT count(*) FROM pragma_collation_list WHERE name = 'Latin'"), "no Latin collation"
    sError = pvOpenError("hDB=" & cn.Properties("Database Handle").Value & ";RC6 Compat=True")
    AssertTrue InStr(sError, "RC6 Compat") > 0, "RC6 Compat with hDB: " & sError
    Set cnShared = SqliteOpenConnection("hDB=" & cn.Properties("Database Handle").Value)
    AssertTrue cnShared.Execute("SELECT -1 AS x").Fields(0).Type <> adDouble, "hDB of a connection without RC6 Compat"
    cnShared.Close
    cn.Close
    Set cn = SqliteOpenConnection("Data Source=""" & sFile & """;RC6Compat=True")
    vCases = Array( _
        "'abc' LIKE 'A%'", "integer 1", "'abc' LIKE 'a_c'", "integer 1", "'a1c' LIKE 'a#c'", "integer 1", "'abc' LIKE '[a-c]BC'", "integer 1", "'' LIKE '%'", "integer 0", "NULL LIKE 'a'", "null NULL", "'a' LIKE NULL", "integer 0", "'a%c' LIKE 'a[%]c'", "integer 0", "'b' LIKE '[!a-z]'", "integer 0", "123 LIKE '1%'", "integer 1", _
        "char(1046, 1072) LIKE char(1078) || '%'", "integer 1", "char(228) LIKE 'a'", "integer 0", "'abc' NOT LIKE 'A%'", "integer 0", "'a[' LIKE 'a['", "ERR Invalid pattern string", "char(1046) LIKE char(1078) ESCAPE 'x'", "integer 0", "lower('ABC' || char(1046))", "text 'abc" & ChrW$(1078) & "'", "upper(x'6162')", "text 'AB'", _
        "lower(123)", "integer 123", "lcase$(1.5)", "real 1.5", "ucase$(NULL)", "null NULL", "round(2.5)", "real 2.0", "round(3.5)", "real 4.0", "round(-2.5)", "real -2.0", "round(2.675, 2)", "real 2.68", "round(0.125, 2)", "real 0.12", "round('abc')", "real 0.0", "round(1, 2, 3)", "null NULL", "round()", "null NULL", _
        "round(25, -1)", "ERR Invalid procedure call or argument", "iif(1, 'a', 'b')", "text 'a'", "iif(NULL, 'a', 'b')", "null NULL", "iif('1x', 'a', 'b')", "text 'a'", "iif(0.5, 'a', 'b')", "text 'b'", "iif(4294967296, 'a', 'b')", "text 'b'", "iif(1, x'41', 'b')", "blob X'41'", "cdate('2024-01-02')", "text '2024-01-02 00:00:00'", _
        "cdate(45000.5)", "text '2023-03-15 12:00:00'", "cdate('13:14:15')", "text '1899-12-30 13:14:15'", "cdate('2024-02-30')", "text '2024-02-30'", "cdate('02.01.2024')", "text '1900-01-01 00:14:24'", "cdate(-1.25)", "text '1899-12-29 06:00:00'", "cdate(NULL)", "null NULL", "cshortdate(45000.5)", "text '2023-03-15'", _
        "cshortdate('2024-01-02T13:14:15')", "text '2024-01-02T13:14:15'", "ctime(0.5)", "text '12:00:00'", "ctime('abc')", "text '00:00:00'", "cdbl('2024-01-02 12:00:00')", "real 45293.5", "cdbl('13:14:15')", "real 0.5515625", "cdbl('1,5')", "real 1.0", "round(cdbl('99:99:99') * 86400)", "real 362439.0", "cdbl('2024-01-02 ')", "real 2024.0", _
        "clng(2.5)", "integer 2", "clng(3.5)", "integer 4", "clng('2024-01-02')", "integer 45293", "clng(1e10)", "ERR Overflow", "ccur(1.23456)", "real 1.2346", "ccur('2024-01-02')", "real 2024.0", "datediff('d', '2024-01-01', '2024-03-01')", "real 60.0", "datediff('m', '2024-01-31', '2024-02-01')", "real 1.0", _
        "datediff('h', 0.5, 1)", "real 12.0", "datediff('d', NULL, '2024-01-01')", "null NULL", "datediff('d', '2024-01-01', NULL)", "real -45292.0", "datediff('d', '2024-01-01')", "null NULL", "datediff('x', '2024-01-01', '2024-01-02')", "ERR Invalid procedure call or argument", "datepart('y', '2024-03-05')", "integer 65", _
        "datepart('w', '2024-03-05', 2)", "integer 2", "datepart('ww', '2024-12-30', 2, 3)", "integer 53", "datepart('yyyy', '2024-03-05', 1, 1, 1)", "null NULL", "format$(1234.5, '0.000')", "text '1234.500'", "format$('2024-01-02', 'dd.mm.yyyy')", "text '02.01.2024'", "format$('abc', '>')", "text 'ABC'", _
        "format$('abc', '@@@@@')", "text '  abc'", "format$(-5, '0;(0)')", "text '(5)'", "format$(9223372036854775807)", "text '9223372036854775807'", "format$(1e16)", "text '10000000000000000'", "format$('abc', '0.00')", "text '0.00'", "format$('', '0.00')", "text ''", "format$('2024-13-45', 'yyyy')", "text '2024-13-45'", _
        "format$(NULL)", "null NULL", "format$(2.5, '0')", "text '3'", "instr('abcabc', 'c')", "integer 3", "instr(4, 'abcabc', 'c')", "integer 6", "instr(1, 'abc', 'B', 1)", "integer 2", "instr(5, 'abc', '')", "integer 5", "instr(NULL, 'a')", "null NULL", "instr(1, 'abc', NULL)", "null NULL", "instr(123123, 3)", "integer 3", _
        "instr()", "null NULL", "left$(12345, 2)", "text '12'", "left$('abc', NULL)", "text ''", "right$(12.5, 2)", "text '.5'", "left$('abc', -1)", "ERR Invalid procedure call or argument", "mid$('abcdef', 0, 2)", "text 'ab'", "mid$('abcdef', 2, -1)", "text ''", "mid$('abc', 2, 1, 1)", "text 'abc'", "mid$('abcdef', 2)", "text 'bcdef'", _
        "sgn(-5)", "real -1.0", "sgn('abc')", "real 0.0", "fix(-2.7)", "real -2.0", "sqr(16)", "real 4.0", "pow(2, 10)", "real 1024.0", "pow(NULL, 2)", "null NULL", "pow(2, NULL)", "real 1.0", "log(exp(1))", "real 1.0", "log10(1000)", "real 3.0", "exp(0)", "real 1.0", "exp(710) > 1e308", "integer 1", _
        "abs(asin(-1) - 4.71238898038469) < 1e-14", "integer 1", "abs(acos(-1) - 3.141592653589793) < 1e-15", "integer 1", "abs(atn(1) * 4 - 3.141592653589793) < 1e-15", "integer 1", "abs(tanh(1) - 0.7615941559557649) < 1e-15", "integer 1", "sqr(-1)", "ERR Sqr() or Sqrt()-Function: Argument out of Range", _
        "log(0)", "ERR Log()-Function: Argument out of Range", "log10('abc')", "ERR Log10()-Function: Argument out of Range", "asin(2)", "ERR ASin()-Function: Argument out of Range", "acos(2)", "ERR ACos()-Function: Argument out of Range", "pow(-8, 1.0 / 3)", "ERR Invalid procedure call or argument", _
        "char(1046) = char(1078) COLLATE NOCASE", "integer 1", "char(40000) < 'a' COLLATE NOCASE", "integer 1", "'abc' < 'ABD' COLLATE NOCASE", "integer 1", "'a' = char(228) COLLATE Latin", "integer 1", "'A' = 'a' COLLATE Latin", "integer 0", "'A' = 'a' COLLATE Latin_NoCase", "integer 1", "'a-b' = 'ab' COLLATE Latin", "integer 1")
    For lIdx = 0 To UBound(vCases) Step 2
        AssertEqual vCases(lIdx + 1), pvEvalExpr(cn, CStr(vCases(lIdx))), CStr(vCases(lIdx))
    Next
    '--- the aggregates take the value at the lowest/highest sort key
    AssertEqual "2.0 1.0", pvQueryValue(cn, "SELECT quote(first(x, k)) || ' ' || quote(last(x, k)) FROM (SELECT 1 AS x, 3 AS k UNION ALL SELECT 2, 1 UNION ALL SELECT 3, 2)"), "first/last"
    AssertEqual "1.0 2.0", pvQueryValue(cn, "SELECT quote(first(x, k)) || ' ' || quote(last(x, k)) FROM (SELECT 1 AS x, 0 AS k UNION ALL SELECT 2, 1 UNION ALL SELECT 3, 1)"), "first/last of equal keys"
    AssertEqual "NULL", pvQueryValue(cn, "SELECT quote(first(x, k)) FROM (SELECT 7 AS x, 1 AS k) WHERE 0"), "first of no rows"
    sError = pvEvalExpr(cn, "(SELECT first(1))")
    AssertTrue InStr(sError, "First() needs exactly two parameters") > 0, "first(x): " & sError
    '--- NOCASE of the UTF-8 file: the unique index takes Cyrillic case as equal, Latin_NoCase sorts accents with their letters
    cn.Execute "INSERT INTO n VALUES (char(1046))", , adExecuteNoRecords
    sError = pvExecuteError(cn, "INSERT INTO n VALUES (char(1078))")
    AssertTrue InStr(sError, "UNIQUE") > 0, "NOCASE unique index: " & sError
    cn.Execute "CREATE TABLE l (v TEXT COLLATE Latin_NoCase);INSERT INTO l VALUES ('b'), (char(228) || 'x'), ('A'), ('c')", , adExecuteNoRecords
    AssertEqual "A," & ChrW$(228) & "x,b,c", pvQueryValue(cn, "SELECT group_concat(v, ',') FROM (SELECT v FROM l ORDER BY v)"), "Latin_NoCase order"
    '--- a connection sharing the handle inherits RC6 Compat with the recordset part, also after the owner closes
    Set cnShared = SqliteOpenConnection("hDB=" & cn.Properties("Database Handle").Value)
    cn.Close
    AssertEqual adDouble, cnShared.Execute("SELECT -1 AS x").Fields(0).Type, "hDB of an RC6 Compat connection"
    AssertEqual "real 2.0", pvEvalExpr(cnShared, "round(2.5)"), "RC6 round on the shared handle"
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT NULL AS Discount, 0.0 AS Quantity", cnShared, adOpenStatic, adLockBatchOptimistic
    pvAssertField rs.Fields("Discount"), adVariant, 16
    pvAssertField rs.Fields("Quantity"), adDouble, 8
    rs.Close
    cnShared.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

'--- typeof and quote of sExpr, or ERR and the message
Private Function pvEvalExpr(cn As ADODB.Connection, sExpr As String) As String
    Dim rs              As ADODB.Recordset

    On Error GoTo EH
    Set rs = cn.Execute("SELECT typeof(" & sExpr & ") || ' ' || quote(" & sExpr & ")")
    pvEvalExpr = rs.Fields(0).Value & vbNullString
    Exit Function
EH:
    pvEvalExpr = "ERR " & Err.Description
End Function

'--- server-side cursors of every kind report base columns, keys, defaults, uniqueness and RC6's ColumnType/OriginalDataType
Private Sub TestFieldProperties()
    Const FUNC_NAME     As String = "TestFieldProperties"
    Const STR_SQL       As String = "SELECT id, code, qty, sd, 1 AS x FROM k"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim vCursor         As Variant
    Dim rs              As ADODB.Recordset

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = pvCreateDb("fieldprops", "CREATE TABLE k (id INTEGER PRIMARY KEY, code VARCHAR(10) NOT NULL UNIQUE, qty DECIMAL(10,2) DEFAULT 1.5, sd SHORTDATE);" & _
        "INSERT INTO k VALUES (1, 'a', 2, '2024-01-02')")
    TraceLog "=== " & FUNC_NAME
    Set cn = pvOpenConnection(sFile)
    For Each vCursor In Array(adOpenForwardOnly, adOpenStatic, adOpenKeyset)
        Set rs = New ADODB.Recordset
        rs.Open STR_SQL, cn, vCursor, adLockReadOnly
        AssertEqual "1|INTEGER||True|True|k", pvFieldProps(rs!id), "id with cursor " & vCursor
        AssertEqual "3|VARCHAR(10)||True|False|k", pvFieldProps(rs!code), "code with cursor " & vCursor
        AssertEqual "2|DECIMAL(10,2)|1.5|False|False|k", pvFieldProps(rs!qty), "qty with cursor " & vCursor
        AssertEqual "8|SHORTDATE||False|False|k", pvFieldProps(rs!sd), "sd with cursor " & vCursor
        AssertEqual "1|||False|False|", pvFieldProps(rs!x), "expression with cursor " & vCursor
        rs.Close
    Next
    rs.Open "k", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
    AssertEqual "3|VARCHAR(10)||True|False|k", pvFieldProps(rs!code), "code of an updatable keyset"
    rs!code.Value = "b"
    rs.Update
    AssertEqual "b", pvQueryValue(cn, "SELECT code FROM k"), "update after reading the properties"
    rs.Close
    cn.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub
'--- Password and Encryption: the SQLCipher fixtures of sqlite3mc (legacy=1..4, key secret), a new file, rollbacks, wrong keys
Private Sub TestEncryption()
    Const FUNC_NAME     As String = "TestEncryption"
    Dim lIdx            As Long
    Dim sFile           As String
    Dim sConnStr        As String
    Dim cn              As ADODB.Connection
    Dim lCount          As Long
    Dim sError          As String
    Dim sData           As String
    Dim oFso            As Object
    Dim sCopy           As String

    On Error GoTo EH
    TestBegin FUNC_NAME
    TraceLog "=== " & FUNC_NAME
    For lIdx = 4 To 1 Step -1
        sFile = App.Path & "\test_cipher" & lIdx & ".db"
        pvDeleteFile sFile
        FileCopy App.Path & "\fixtures\sqlcipher" & lIdx & ".sqlite", sFile
        sConnStr = "Data Source=" & sFile & ";Password=secret;Encryption=SQLCipher" & lIdx
        Set cn = SqliteOpenConnection(sConnStr)
        AssertEqual "hello sqlcipher " & lIdx, pvQueryValue(cn, "SELECT s FROM t WHERE id = 1"), "row 1 of fixture " & lIdx
        lCount = pvQueryValue(cn, "SELECT count(*) FROM t")
        AssertTrue lCount > 200, "rows of fixture " & lIdx & ": " & lCount
        AssertEqual "ok", pvQueryValue(cn, "PRAGMA integrity_check"), "integrity of fixture " & lIdx
        AssertEqual 2, pvQueryValue(cn, "PRAGMA temp_store"), "temp_store MEMORY"
        '--- a tiny cache spills the changes to the file, so the rollback reads the encrypted journal back
        cn.Execute "PRAGMA cache_size = 2", , adExecuteNoRecords
        cn.Execute "UPDATE t SET s = upper(s) WHERE id > 100", , adExecuteNoRecords
        cn.BeginTrans
        cn.Execute "DELETE FROM t WHERE id > 1", , adExecuteNoRecords
        cn.Execute "INSERT INTO t (s) SELECT hex(randomblob(200)) FROM t", , adExecuteNoRecords
        cn.RollbackTrans
        AssertEqual lCount, pvQueryValue(cn, "SELECT count(*) FROM t"), "rows after rollback " & lIdx
        AssertEqual "ok", pvQueryValue(cn, "PRAGMA integrity_check"), "integrity after rollback " & lIdx
        cn.Close
        Set cn = SqliteOpenConnection(sConnStr)
        AssertEqual "ROW", pvQueryValue(cn, "SELECT substr(s, 1, 3) FROM t WHERE id = 150"), "update kept " & lIdx
        If lIdx = 1 Then
            sError = pvExecuteError(cn, "PRAGMA rekey = 'other'")
            AssertTrue InStr(sError, "SQLCipher1") > 0, "rekey of SQLCipher1: " & sError
        End If
        cn.Close
        sError = pvOpenError("Data Source=" & sFile & ";Password=wrong;Encryption=SQLCipher" & lIdx)
        AssertTrue LenB(sError) <> 0, "wrong password " & lIdx
        '--- SQLCipher 1 has no HMAC, its garbage header may fail differently
        If lIdx > 1 Then
            AssertTrue InStr(sError, "wrong Password") > 0, "wrong password message " & lIdx & ": " & sError
            sError = pvOpenError("Data Source=" & sFile & ";Password=secret;Encryption=SQLCipher" & (lIdx Mod 3) + 2)
            AssertTrue InStr(sError, "wrong Password") > 0, "other Encryption " & lIdx & ": " & sError
        End If
    Next
    '--- a changed byte fails the HMAC of its page
    sFile = App.Path & "\test_cipher4.db"
    pvFlipFileByte sFile, 2 * 4096 + 100
    Set cn = SqliteOpenConnection("Data Source=" & sFile & ";Password=secret")
    sError = pvExecuteError(cn, "UPDATE t SET s = s")
    AssertTrue InStr(sError, "malformed") > 0, "tampered page: " & sError
    cn.Close
    '--- a new file is SQLCipher 4 by default, with nothing readable on the disk
    sFile = pvCreateDb("cipher_new")
    sConnStr = "Data Source=" & sFile & ";Password=pa55 w0rd"
    Set cn = SqliteOpenConnection(sConnStr)
    cn.Execute "CREATE TABLE t (id INTEGER PRIMARY KEY, s TEXT);INSERT INTO t (s) VALUES ('first plain text')", , adExecuteNoRecords
    cn.Execute "INSERT INTO t (s) SELECT 'more plain text ' || hex(randomblob(100)) FROM t, t AS t2, t AS t3", , adExecuteNoRecords
    AssertEqual 4096, pvQueryValue(cn, "PRAGMA page_size"), "page_size of a new file"
    AssertEqual "ok", pvQueryValue(cn, "PRAGMA integrity_check"), "integrity of a new file"
    cn.Execute "VACUUM", , adExecuteNoRecords
    cn.Close
    sData = StrConv(pvReadFileBytes(sFile), vbUnicode)
    AssertTrue InStr(sData, "plain text") = 0, "no plain text on the disk"
    AssertTrue InStr(sData, "SQLite format") = 0, "no SQLite header on the disk"
    AssertTrue InStr(pvQueryDb(sFile, "SELECT count(*) FROM t"), "<error") = 1, "no password: " & pvQueryDb(sFile, "SELECT count(*) FROM t")
    Set cn = SqliteOpenConnection(sConnStr)
    AssertEqual "first plain text", pvQueryValue(cn, "SELECT s FROM t WHERE id = 1"), "reopened new file"
    AssertEqual "ok", pvQueryValue(cn, "PRAGMA integrity_check"), "integrity after VACUUM"
    cn.Close
    sError = pvOpenError("Data Source=" & sFile & ";Password=pa55 w0rD")
    AssertTrue InStr(sError, "wrong Password") > 0, "wrong case: " & sError
    sError = pvOpenError("Data Source=" & sFile & ";Password=pa55 w0rd;Encryption=SQLCipher3")
    AssertTrue InStr(sError, "wrong Password") > 0, "SQLCipher3 on a SQLCipher4 file: " & sError
    '--- PRAGMA rekey rewrites the file in place and the connection goes on with the new key
    Set cn = SqliteOpenConnection(sConnStr)
    cn.Execute "INSERT INTO t (s) WITH RECURSIVE c(v) AS (SELECT 1 UNION ALL SELECT v + 1 FROM c WHERE v < 500) SELECT 'bulk ' || hex(randomblob(100)) FROM c", , adExecuteNoRecords
    cn.Execute "PRAGMA rekey = 'n3w key'", , adExecuteNoRecords
    AssertEqual "first plain text", pvQueryValue(cn, "SELECT s FROM t WHERE id = 1"), "read after rekey"
    cn.Execute "INSERT INTO t (s) VALUES ('after rekey')", , adExecuteNoRecords
    '--- a VACUUM that cannot run leaves the key as it was
    cn.BeginTrans
    sError = pvExecuteError(cn, "PRAGMA rekey = 'other'")
    AssertTrue InStr(sError, "rekey failed") > 0, "rekey in a transaction: " & sError
    cn.RollbackTrans
    sError = pvExecuteError(cn, "PRAGMA rekey = ''")
    AssertTrue InStr(sError, "needs a password") > 0, "empty rekey: " & sError
    cn.Close
    sError = pvOpenError(sConnStr)
    AssertTrue InStr(sError, "wrong Password") > 0, "old password after rekey: " & sError
    sConnStr = "Data Source=" & sFile & ";Password=n3w key"
    Set cn = SqliteOpenConnection(sConnStr)
    AssertEqual 503, pvQueryValue(cn, "SELECT count(*) FROM t"), "rows after rekey"
    AssertEqual "ok", pvQueryValue(cn, "PRAGMA integrity_check"), "integrity after rekey"
    '--- VACUUM INTO writes an unencrypted copy
    sCopy = App.Path & "\test_cipher_plaincopy.db"
    pvDeleteFile sCopy
    cn.Execute "VACUUM INTO '" & sCopy & "'", , adExecuteNoRecords
    AssertEqual "503", pvQueryDb(sCopy, "SELECT count(*) FROM t"), "VACUUM INTO an unencrypted copy"
    '--- a hot journal left by a crash: copies of the file and its journal in the middle of a transaction that spilled
    Set oFso = CreateObject("Scripting.FileSystemObject")
    sCopy = App.Path & "\test_cipher_crash.db"
    pvDeleteFile sCopy
    pvDeleteFile sCopy & "-journal"
    cn.Execute "PRAGMA cache_size = 2", , adExecuteNoRecords
    cn.BeginTrans
    cn.Execute "UPDATE t SET s = 'changed'", , adExecuteNoRecords
    oFso.CopyFile sFile, sCopy
    oFso.CopyFile sFile & "-journal", sCopy & "-journal"
    cn.RollbackTrans
    cn.Close
    AssertTrue LenB(Dir$(sCopy & "-journal")) <> 0, "hot journal copied"
    Set cn = SqliteOpenConnection("Data Source=" & sCopy & ";Password=n3w key")
    AssertEqual 0, pvQueryValue(cn, "SELECT count(*) FROM t WHERE s = 'changed'"), "hot journal rolled back"
    AssertEqual 503, pvQueryValue(cn, "SELECT count(*) FROM t"), "rows after the hot journal"
    AssertEqual "ok", pvQueryValue(cn, "PRAGMA integrity_check"), "integrity after the hot journal"
    cn.Close
    AssertTrue LenB(Dir$(sCopy & "-journal")) = 0, "hot journal gone"
    '--- an unencrypted file does not open with a password
    sFile = pvCreateDb("cipher_plain", "CREATE TABLE t (id INTEGER PRIMARY KEY)")
    sError = pvOpenError("Data Source=" & sFile & ";Password=x")
    AssertTrue InStr(sError, "wrong Password") > 0, "plain file with a password: " & sError
    '--- options
    sError = pvOpenError("Data Source=" & sFile & ";Encryption=SQLCipher4")
    AssertTrue InStr(sError, "needs a Password") > 0, "Encryption without Password: " & sError
    sError = pvOpenError("Data Source=" & sFile & ";Password=x;Encryption=RC4")
    AssertTrue InStr(sError, "Invalid Encryption") > 0, "invalid Encryption: " & sError
    sError = pvOpenError("Data Source=" & sFile & ";Password=x;Journal Mode=WAL")
    AssertTrue InStr(sError, "WAL") > 0, "WAL with Password: " & sError
    sError = pvOpenError("hDB=1;Password=x")
    AssertTrue InStr(sError, "hDB") > 0, "hDB with Password: " & sError
    AssertEqual "Data Source=a;Password=***;Mode=Read", MaskConnStrOption("Data Source=a;Password=secret;Mode=Read", STR_PASSWORD_KEYS), "masked password"
    AssertEqual "pwd=*** ;x=1", MaskConnStrOption("pwd='a;''b' ;x=1", STR_PASSWORD_KEYS), "masked quoted pwd"
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

'--- inverts the byte at lOffset (from 0) of sFile
Private Sub pvFlipFileByte(sFile As String, ByVal lOffset As Long)
    Dim lFile           As Long
    Dim bytValue        As Byte

    lFile = FreeFile
    Open sFile For Binary Access Read Write As #lFile
    Get #lFile, lOffset + 1, bytValue
    bytValue = bytValue Xor &HFF
    Put #lFile, lOffset + 1, bytValue
    Close #lFile
End Sub

Private Function pvReadFileBytes(sFile As String) As Byte()
    Dim lFile           As Long
    Dim baData()        As Byte

    lFile = FreeFile
    Open sFile For Binary Access Read As #lFile
    ReDim baData(0 To LOF(lFile) - 1) As Byte
    Get #lFile, , baData
    Close #lFile
    pvReadFileBytes = baData
End Function

'--- connection string options of Microsoft.Data.Sqlite and System.Data.SQLite: Mode, PRAGMAs, value formats
Private Sub TestConnOptions()
    Const FUNC_NAME     As String = "TestConnOptions"
    Const STR_GUID      As String = "{0B9B5F55-1A2B-4C3D-8E9F-A1B2C3D4E5F6}"
    Dim sFile           As String
    Dim sError          As String
    Dim cn              As ADODB.Connection
    Dim dblStart        As Double
    Dim rs              As ADODB.Recordset
    Dim vFormats        As Variant
    Dim lIdx            As Long

    On Error GoTo EH
    TestBegin FUNC_NAME
    TraceLog "=== " & FUNC_NAME
    '--- Mode=ReadWrite does not create a missing file, ReadWriteCreate (the default) does
    sFile = App.Path & "\test_connoptions.db"
    pvDeleteFile sFile
    sError = pvOpenError("Data Source=""" & sFile & """;Mode=ReadWrite")
    AssertTrue InStr(sError, "unable to open") > 0, "ReadWrite of a missing file: " & sError
    AssertTrue LenB(Dir$(sFile)) = 0, "ReadWrite creates no file"
    sError = pvOpenError("Data Source=""" & sFile & """;Mode=Write")
    AssertTrue InStr(sError, "Invalid Mode") > 0, "invalid Mode: " & sError
    Set cn = SqliteOpenConnection("Data Source=""" & sFile & """;Mode=ReadWriteCreate")
    cn.Execute "CREATE TABLE p (id INTEGER PRIMARY KEY);CREATE TABLE c (id INTEGER PRIMARY KEY, p INTEGER REFERENCES p(id))", , adExecuteNoRecords
    AssertEqual 0, pvQueryValue(cn, "PRAGMA foreign_keys"), "foreign_keys left alone"
    cn.Close
    '--- a bare file name without any Key=Value pair
    Set cn = SqliteOpenConnection(sFile)
    AssertEqual 2, pvQueryValue(cn, "SELECT count(*) FROM sqlite_master WHERE name IN ('p', 'c')"), "bare file name"
    AssertEqual sFile, cn.Properties("Data Source").Value, "Data Source of a bare file name"
    cn.Close
    Set cn = SqliteOpenConnection("Data Source=""" & sFile & """;Mode=ReadWrite;Foreign Keys=True;Synchronous=Normal;Busy Timeout=0.25")
    AssertEqual 1, pvQueryValue(cn, "PRAGMA foreign_keys"), "Foreign Keys=True"
    AssertEqual 1, pvQueryValue(cn, "PRAGMA synchronous"), "Synchronous=Normal"
    AssertEqual 250, pvQueryValue(cn, "PRAGMA busy_timeout"), "Busy Timeout in seconds"
    AssertTrue InStr(pvExecuteError(cn, "INSERT INTO c VALUES (1, 7)"), "FOREIGN KEY") > 0, "foreign key enforced"
    cn.Close
    Set cn = SqliteOpenConnection("Data Source=""" & sFile & """;ForeignKeys=False;BusyTimeoutMs=300")
    AssertEqual 0, pvQueryValue(cn, "PRAGMA foreign_keys"), "Foreign Keys=False"
    AssertEqual 300, pvQueryValue(cn, "PRAGMA busy_timeout"), "BusyTimeoutMs still in milliseconds"
    cn.Close
    Set cn = SqliteOpenConnection("Data Source=""" & sFile & """;Locking Mode=Exclusive")
    AssertEqual "exclusive", pvQueryValue(cn, "PRAGMA locking_mode"), "Locking Mode=Exclusive"
    cn.Close
    '--- Command Timeout is cn.CommandTimeout, a statement past it is interrupted
    Set cn = SqliteOpenConnection("Data Source=""" & sFile & """;Command Timeout=1")
    AssertEqual 1, cn.CommandTimeout, "Command Timeout"
    dblStart = Timer
    sError = pvExecuteError(cn, "WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i + 1 FROM n WHERE i < 2000000000) SELECT COUNT(*) FROM n")
    AssertTrue InStr(sError, "&H80040E31 Query timeout expired") > 0, "statement past Command Timeout: " & sError
    AssertTrue Timer - dblStart < 10, "interrupted after Command Timeout"
    AssertEqual 3, pvQueryValue(cn, "SELECT 1 + 2"), "connection works after a timeout"
    cn.Close
    sError = pvOpenError("Data Source=""" & sFile & """;locking_mode=Shared")
    AssertTrue InStr(sError, "Invalid Locking Mode") > 0, "invalid Locking Mode: " & sError
    sError = pvOpenError("Data Source=""" & sFile & """;Synchronous=Fast")
    AssertTrue InStr(sError, "Invalid Synchronous") > 0, "invalid Synchronous: " & sError
    sError = pvOpenError("Data Source=""" & sFile & """;Foreign Keys=Maybe")
    AssertTrue InStr(sError, "Invalid Foreign Keys") > 0, "invalid Foreign Keys: " & sError
    sError = pvOpenError("Data Source=""" & sFile & """;DateTime Format=Fortnight")
    AssertTrue InStr(sError, "Invalid DateTime Format") > 0, "invalid DateTime Format: " & sError
    sError = pvOpenError("Data Source=""" & sFile & """;Regexp Engine=PCRE")
    AssertTrue InStr(sError, "Invalid Regexp Engine") > 0, "invalid Regexp Engine: " & sError
    sError = pvOpenError("Data Source=""" & sFile & """;Command Timeout=1.5")
    AssertTrue InStr(sError, "Invalid Command Timeout") > 0, "invalid Command Timeout: " & sError
    pvDeleteFile sFile
    '--- spaced keys, Unix dates, GUID text and INTEGER as adBigInt
    sFile = pvCreateDb("connoptions", "CREATE TABLE g (id INTEGER PRIMARY KEY, u GUID, d DATETIME, sd SHORTDATE, s TEXT)")
    Set cn = SqliteOpenConnection("Data Source=""" & sFile & """;Cache Size=10;Text Column Size=100;Temp Directory=""" & App.Path & """;" & _
        "DateTime Format=Unix;Binary GUID=False;Integer As BigInt=True")
    AssertEqual -10240, pvQueryValue(cn, "PRAGMA cache_size"), "Cache Size in MB"
    Set rs = New ADODB.Recordset
    rs.Open "g", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
    pvAssertField rs.Fields("id"), adBigInt, 8
    pvAssertField rs.Fields("s"), adVarWChar, 100
    rs.AddNew
    rs!u.Value = STR_GUID
    rs!d.Value = #1/2/2024 3:04:05 AM#
    rs!sd.Value = #1/2/2024#
    rs.Update
    rs.AddNew
    rs!d.Value = #6/1/1800 6:00:00 PM#
    rs.Update
    AssertEqual "text|integer|integer", pvQueryValue(cn, "SELECT typeof(u) || '|' || typeof(d) || '|' || typeof(sd) FROM g WHERE id = 1"), "stored types"
    AssertEqual "1704164645|1704153600", pvQueryValue(cn, "SELECT d || '|' || sd FROM g WHERE id = 1"), "Unix time"
    AssertEqual STR_GUID, pvQueryValue(cn, "SELECT u FROM g WHERE id = 1"), "GUID text"
    rs.Requery
    AssertEqual STR_GUID, rs!u.Value, "GUID read back"
    AssertEqual #1/2/2024 3:04:05 AM#, rs!d.Value, "date read back"
    AssertEqual #1/2/2024#, rs!sd.Value, "short date read back"
    rs.MoveNext
    AssertEqual #6/1/1800 6:00:00 PM#, rs!d.Value, "date before 1899 read back"
    rs.Filter = "d = #2024-01-02 03:04:05#"
    AssertEqual 1, rs.RecordCount, "filter on a Unix date"
    rs.Filter = "u = '" & STR_GUID & "'"
    AssertEqual 1, rs.RecordCount, "filter on GUID text"
    rs.Close
    cn.Close
    '--- every DateTime Format stores the same date its own way and reads it back
    vFormats = Array("ISO8601", "text|2024-01-02 03:04:05", "UnixEpoch", "integer|1704164645", "JulianDay", "real|2460311.627836", _
        "Ticks", "integer|638397614450000000", "InvariantCulture", "text|01/02/2024 03:04:05", "CurrentCulture", "text|" & CStr(#1/2/2024 3:04:05 AM#))
    For lIdx = 0 To UBound(vFormats) Step 2
        sFile = pvCreateDb("dateformat", "CREATE TABLE t (id INTEGER PRIMARY KEY, d DATETIME)")
        Set cn = SqliteOpenConnection("Data Source=""" & sFile & """;DateTime Format=" & vFormats(lIdx))
        Set rs = New ADODB.Recordset
        rs.Open "t", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
        rs.AddNew
        rs!d.Value = #1/2/2024 3:04:05 AM#
        rs.Update
        AssertEqual vFormats(lIdx + 1), pvQueryValue(cn, "SELECT typeof(d) || '|' || CASE typeof(d) WHEN 'real' THEN printf('%.6f', d) ELSE d END FROM t"), _
            "stored as " & vFormats(lIdx)
        rs.Requery
        AssertEqual #1/2/2024 3:04:05 AM#, rs!d.Value, "read back as " & vFormats(lIdx)
        rs.Close
        cn.Close
    Next
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

'--- the provider's ProgID needs the Provider class registered (regsvr32 of the DLL or a manifest)
Private Sub TestProviderProgId()
    Const FUNC_NAME     As String = "TestProviderProgId"
    Const STR_PROGID    As String = "OledbSqlite.Provider"
    Dim uClsid          As VBGUID
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim sConnStr        As String
    Dim cnCopy          As ADODB.Connection

    On Error GoTo EH
    TestBegin FUNC_NAME
    TraceLog "=== " & FUNC_NAME
    If CLSIDFromProgID(StrPtr(STR_PROGID), uClsid) < 0 Then
        TestLog "  skipped: no " & STR_PROGID
        Exit Sub
    End If
    sFile = pvCreateDb("provider", "CREATE TABLE t (id INTEGER PRIMARY KEY, name TEXT);INSERT INTO t (name) VALUES ('a'), ('b')")
    Set cn = SqliteOpenConnection("Data Source=""" & sFile & """;Cache Size=10")
    AssertEqual STR_PROGID, cn.Provider, "cn.Provider"
    sConnStr = cn.ConnectionString
    AssertTrue InStr(sConnStr, "Provider=" & STR_PROGID & ";") = 1, "cn.ConnectionString: " & sConnStr
    AssertTrue InStr(sConnStr, "Extended Properties=""Data Source=") > 0, "options in Extended Properties: " & sConnStr
    '--- a connection string of the provider opens through the class factory while a connection is open
    Set cnCopy = New ADODB.Connection
    cnCopy.Open sConnStr
    AssertEqual 2, pvQueryValue(cnCopy, "SELECT COUNT(*) FROM t"), "reopened from cn.ConnectionString"
    AssertEqual -10240, pvQueryValue(cnCopy, "PRAGMA cache_size"), "Cache Size of Extended Properties"
    cnCopy.Close
    cnCopy.Open "Provider=" & STR_PROGID & ";Data Source=" & sFile & ";Mode=Read"
    AssertEqual 2, pvQueryValue(cnCopy, "SELECT COUNT(*) FROM t"), "opened by ProgID"
    AssertTrue InStr(LCase$(pvExecuteError(cnCopy, "INSERT INTO t (name) VALUES ('c')")), "readonly") > 0, "Mode=Read"
    cnCopy.Close
    cn.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Sub TestAsAny()
    Const FUNC_NAME     As String = "TestAsAny"
    Dim sText           As String
    Dim lValue          As Long
    Dim uRow            As UcsProbeRow
    Dim vValue          As Variant
    Dim aValues(0 To 1) As Variant
    Dim lByRef          As Long

    On Error GoTo EH
    TestBegin FUNC_NAME
    sText = "ABCD"
    Call CopyMemory(lValue, sText, 4)
    AssertEqual StrPtr(sText), lValue, "String var"
    uRow.Text = "ABCD"
    Call CopyMemory(lValue, uRow.Text, 4)
    AssertEqual StrPtr(uRow.Text), lValue, "String UDT member"
    vValue = 12345&
    Call CopyMemory(lValue, vValue, 4)
    AssertEqual vbLong, lValue And &HFFFF&, "Variant Long"
    vValue = "ABCD"
    Call CopyMemory(lValue, vValue, 4)
    AssertEqual vbString, lValue And &HFFFF&, "Variant String"
    aValues(1) = 1.5
    Call CopyMemory(lValue, aValues(1), 4)
    AssertEqual vbDouble, lValue And &HFFFF&, "Variant array element"
    uRow.Value = CCur(2)
    Call CopyMemory(lValue, uRow.Value, 4)
    AssertEqual vbCurrency, lValue And &HFFFF&, "Variant UDT member"
    lByRef = 7
    AssertEqual &H4003&, pvGetByRefVt(lByRef), "Variant ByRef param (VT_BYREF|VT_I4)"
    AssertEqual vbString, pvGetReturnVt(), "Variant return value"
    '--- writes go to the variable itself, a constant source goes through a temporary of its type
    vValue = 12345&
    Call CopyMemory(vValue, vbInteger, 2)
    AssertEqual vbInteger, VarType(vValue), "vt of a constant written into a Variant"
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Function pvGetByRefVt(vParam As Variant) As Long
    Call CopyMemory(pvGetByRefVt, vParam, 2)
End Function

Private Function pvGetReturnVt() As Long
    Dim vValue          As Variant

    vValue = pvGetStringVariant()
    Call CopyMemory(pvGetReturnVt, vValue, 2)
End Function

Private Function pvGetStringVariant() As Variant
    Dim nVt             As Integer

    pvGetStringVariant = "x"
    Call CopyMemory(nVt, pvGetStringVariant, 2)
    If nVt <> vbString Then
        pvGetStringVariant = Empty
    End If
End Function

Private Function pvOpenSharedFts(cn As ADODB.Connection, sFilter As String, sSort As String) As ADODB.Recordset
    Set pvOpenSharedFts = New ADODB.Recordset
    With pvOpenSharedFts
        .CursorLocation = adUseServer
        .Open "h", cn, adOpenKeyset, adLockReadOnly, adCmdTableDirect
        .Filter = sFilter
        .Sort = sSort
    End With
End Function

Private Function pvGetIds(rs As ADODB.Recordset) As String
    If Not (rs.BOF And rs.EOF) Then
        rs.MoveFirst
    End If
    pvGetIds = pvFieldValues(rs, "id", 100)
End Function

'--- filtered and sorted server recordset of test\test_db2.db contragents read as GridEX loads it: CacheSize 1,
'--- MoveFirst/MoveNext to EOF reading every field, /chapscan:N runs case N only
Private Sub TestChapterScan(Optional ByVal OnlyCase As Long)
    Const FUNC_NAME     As String = "TestChapterScan"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim rs              As ADODB.Recordset
    Dim vCase           As Variant
    Dim dblTimer        As Double
    Dim rsClone         As ADODB.Recordset
    Dim dblView         As Double
    Dim lCount          As Long
    Dim dblMove         As Double
    Dim dblRead         As Double
    Dim lCase           As Long

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = App.Path & "\test_db2.db"
    If LenB(Dir$(sFile)) = 0 Then
        TestLog "  skipped: no " & sFile
        Exit Sub
    End If
    Set cn = pvOpenConnection(sFile, ReadOnly:=True)
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseServer
    rs.Open "contragents", cn, adOpenKeyset, adLockReadOnly, adCmdTableDirect
    For Each vCase In Array(Array(vbNullString, vbNullString), Array(vbNullString, "Name"), Array("Name LIKE '*а*'", vbNullString), _
            Array("Name LIKE '*а*'", "Name"), Array("Name LIKE '*иван*'", "Name"), Array("Name LIKE 'MATCH(ет*)' OR Code LIKE 'MATCH(ет*)'", "CgTypeName DESC, Name"))
        lCase = lCase + 1
        If OnlyCase <> 0 And OnlyCase <> lCase Then
            GoTo NextCase
        End If
        TraceLog "=== " & FUNC_NAME & " filter " & vCase(0) & " sort " & vCase(1)
        dblTimer = Timer
        Set rsClone = rs.Clone(adLockReadOnly)
        If LenB(vCase(0)) <> 0 Then
            rsClone.Filter = vCase(0)
        End If
        If LenB(vCase(1)) <> 0 Then
            rsClone.Sort = vCase(1)
        End If
        rsClone.CacheSize = 1
        dblView = Timer - dblTimer
        dblMove = pvScanRecordset(rsClone, ReadFields:=False)
        dblRead = pvScanRecordset(rsClone, ReadFields:=True)
        lCount = rsClone.RecordCount
        TestLog "  filter '" & vCase(0) & "' sort '" & vCase(1) & "': " & lCount & " rows, view " & Format$(dblView, "0.000") & " s, move " & _
            Format$(dblMove * 1000000# / IIf(lCount > 0, lCount, 1), "0.0") & " us/row, read " & Format$(dblRead, "0.000") & " s (" & _
            Format$(dblRead * 1000000# / IIf(lCount > 0, lCount, 1), "0.0") & " us/row)"
        rsClone.Close
NextCase:
    Next
    rs.Close
    '--- the same rows from a client cursor, what ADO alone costs per row
    Set rs = New ADODB.Recordset
    rs.CursorLocation = adUseClient
    rs.Open "SELECT * FROM contragents WHERE Name GLOB '*[Ии][Вв][Аа][Нн]*' ORDER BY Name", cn, adOpenStatic, adLockReadOnly, adCmdText
    dblMove = pvScanRecordset(rs, ReadFields:=False)
    dblRead = pvScanRecordset(rs, ReadFields:=True)
    lCount = rs.RecordCount
    TestLog "  client '*иван*' sort 'Name': " & lCount & " rows, move " & Format$(dblMove * 1000000# / IIf(lCount > 0, lCount, 1), "0.0") & _
        " us/row, read " & Format$(dblRead, "0.000") & " s (" & Format$(dblRead * 1000000# / IIf(lCount > 0, lCount, 1), "0.0") & " us/row)"
    rs.Close
    cn.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

'--- fetch time and memory of contragents in a client recordset of usp_nom_Get_Contragents on UCSDB (/sqldb:name) through SQLOLEDB (1),
'--- in a client recordset of test\test_db2.db (2) and in a server one of it with the temp FTS index of a filter (3), /memscan:N
Private Sub TestMemScan(ByVal lCase As Long, Optional ByVal CacheSizeMB As Long, Optional SqlDatabase As String)
    Const FUNC_NAME     As String = "TestMemScan"
    Dim cn              As ADODB.Connection
    Dim cmd             As ADODB.Command
    Dim oParam          As ADODB.Parameter
    Dim rs              As ADODB.Recordset
    Dim dblTimer        As Double
    Dim sFile           As String
    Dim lRows           As Long
    Dim oField          As ADODB.Field
    Dim vValue          As Variant

    On Error GoTo EH
    TestBegin FUNC_NAME & " " & lCase & IIf(CacheSizeMB > 0, ", CacheSizeMB=" & CacheSizeMB, vbNullString)
    pvLogMemory "  start"
    sFile = App.Path & "\test_db2.db"
    Set rs = New ADODB.Recordset
    Select Case lCase
    Case 1
        If LenB(SqlDatabase) = 0 Then
            TestLog "  skipped: no /sqldb:name"
            Exit Sub
        End If
        Set cn = New ADODB.Connection
        cn.Open "Provider=SQLOLEDB;Data Source=UCSDB;Initial Catalog=" & SqlDatabase & ";Integrated Security=SSPI;Application Name=OledbSqliteTest"
        pvLogMemory "  connected"
        Set cmd = New ADODB.Command
        Set cmd.ActiveConnection = cn
        cmd.CommandType = adCmdStoredProc
        cmd.CommandText = "dbo.usp_nom_Get_Contragents"
        cmd.CommandTimeout = 600
        cmd.Parameters.Refresh
        For Each oParam In cmd.Parameters
            If oParam.Direction <> adParamReturnValue Then
                oParam.Value = Null
            End If
        Next
        rs.CursorLocation = adUseClient
        dblTimer = Timer
        rs.Open cmd, , adOpenStatic, adLockBatchOptimistic
        Do While rs.State = adStateClosed
            Set rs = rs.NextRecordset
        Loop
        pvLogMemory "  client open " & Format$(Timer - dblTimer, "0.00") & " s, " & rs.RecordCount & " rows x " & rs.Fields.Count & " fields"
    Case 2
        Set cn = pvOpenConnection(sFile, ReadOnly:=True)
        pvLogMemory "  connected"
        rs.CursorLocation = adUseClient
        dblTimer = Timer
        rs.Open "SELECT * FROM contragents", cn, adOpenStatic, adLockBatchOptimistic, adCmdText
        pvLogMemory "  client open " & Format$(Timer - dblTimer, "0.00") & " s, " & rs.RecordCount & " rows x " & rs.Fields.Count & " fields"
    Case 3
        Set cn = SqliteOpenConnection("Data Source=""" & sFile & """" & IIf(CacheSizeMB > 0, ";Cache Size=" & CacheSizeMB, vbNullString))
        pvLogMemory "  connected"
        rs.CursorLocation = adUseServer
        dblTimer = Timer
        rs.Open "contragents", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
        pvLogMemory "  server open " & Format$(Timer - dblTimer, "0.00") & " s, " & rs.RecordCount & " rows x " & rs.Fields.Count & " fields"
        dblTimer = Timer
        rs.Filter = "Name LIKE 'MATCH(*: тодорова)'"
        pvLogMemory "  fts filter " & Format$(Timer - dblTimer, "0.00") & " s, " & rs.RecordCount & " rows"
        rs.Filter = adFilterNone
        dblTimer = Timer
        rs.MoveFirst
        Do While Not rs.EOF
            For Each oField In rs.Fields
                vValue = oField.Value
            Next
            lRows = lRows + 1
            rs.MoveNext
        Loop
        pvLogMemory "  scan of all fields " & Format$(Timer - dblTimer, "0.00") & " s, " & lRows & " rows"
    End Select
    rs.Close
    cn.Close
    pvLogMemory "  closed"
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

'--- the first MATCH(*: ...) filter of the grid on test\test_db1.db and test\test_db2.db contragents, which builds the
'--- temp FTS index, against a second one reusing it, /ftsbuild
Private Sub TestFtsBuild()
    Const FUNC_NAME     As String = "TestFtsBuild"
    Dim vDb             As Variant
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim dblTimer        As Double
    Dim rs              As ADODB.Recordset
    Dim vQuery          As Variant
    Dim rsClone         As ADODB.Recordset

    On Error GoTo EH
    TestBegin FUNC_NAME
    For Each vDb In Array("db1", "db2")
        sFile = App.Path & "\test_" & vDb & ".db"
        If LenB(Dir$(sFile)) = 0 Then
            TestLog "  skipped: no " & sFile
        Else
            dblTimer = Timer
            Set cn = pvOpenConnection(sFile, ReadOnly:=False)
            Set rs = New ADODB.Recordset
            rs.CursorLocation = adUseServer
            rs.Open "contragents", cn, adOpenKeyset, adLockOptimistic, adCmdTableDirect
            TestLog "  " & vDb & " open " & Format$(Timer - dblTimer, "0.000") & " s, " & rs.RecordCount & " rows"
            For Each vQuery In Array("тодорова", "easybox", "софия*")
                Set rsClone = rs.Clone()
                dblTimer = Timer
                rsClone.Filter = "Name LIKE 'MATCH(*: " & vQuery & ")'"
                TestLog "  " & vDb & " filter " & vQuery & ": " & Format$(Timer - dblTimer, "0.000") & " s, " & rsClone.RecordCount & " rows"
                rsClone.Close
            Next
            rs.Close
            cn.Close
        End If
    Next
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

'--- the Name column only of test\test_db2.db contragents from fresh server recordsets and from a client one, CacheSize 1,
'--- MoveFirst/MoveNext twice and GetRows, /namescan
Private Sub TestNameScan()
    Const FUNC_NAME     As String = "TestNameScan"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim rsClient        As ADODB.Recordset
    Dim dblTimer        As Double
    Dim vCase           As Variant
    Dim rs              As ADODB.Recordset

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = App.Path & "\test_db2.db"
    If LenB(Dir$(sFile)) = 0 Then
        TestLog "  skipped: no " & sFile
        Exit Sub
    End If
    Set cn = pvOpenConnection(sFile, ReadOnly:=True)
    Set rsClient = New ADODB.Recordset
    rsClient.CursorLocation = adUseClient
    dblTimer = Timer
    rsClient.Open "SELECT * FROM contragents", cn, adOpenStatic, adLockReadOnly, adCmdText
    TestLog "  client open: " & Format$(Timer - dblTimer, "0.000") & " s"
    For Each vCase In Array(Array(vbNullString, vbNullString), Array("Name LIKE '*иван*'", "Name"))
        Set rs = New ADODB.Recordset
        rs.CursorLocation = adUseServer
        dblTimer = Timer
        rs.Open "contragents", cn, adOpenKeyset, adLockReadOnly, adCmdTableDirect
        TestLog "  server open " & Format$(Timer - dblTimer, "0.000") & " s, " & pvMeasureNameScan(rs, vCase(0), vCase(1))
        rs.Close
        TestLog "  client " & pvMeasureNameScan(rsClient, vCase(0), vCase(1))
    Next
    rsClient.Close
    cn.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

'--- us/row of the typical MoveFirst/MoveNext loop reading Name on a server keyset, best of 7 passes
Private Sub TestTraceBench()
    Const FUNC_NAME     As String = "TestTraceBench"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim vLock           As Variant
    Dim rs              As ADODB.Recordset
    Dim dblBest         As Double
    Dim dblTotal        As Double
    Dim lPass           As Long
    Dim dblTime         As Double

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = App.Path & "\test_db2.db"
    If LenB(Dir$(sFile)) = 0 Then
        TestLog "  skipped: no " & sFile
        Exit Sub
    End If
    Set cn = pvOpenConnection(sFile)
    For Each vLock In Array(adLockReadOnly, adLockOptimistic)
        Set rs = New ADODB.Recordset
        rs.CursorLocation = adUseServer
        rs.Open "contragents", cn, adOpenKeyset, vLock, adCmdTableDirect
        dblBest = 0
        dblTotal = 0
        For lPass = 0 To 7
            dblTime = pvMeasureNameLoop(rs)
            '--- pass 0 warms the page cache
            If lPass > 0 Then
                dblTotal = dblTotal + dblTime
                If dblBest = 0 Or dblTime < dblBest Then
                    dblBest = dblTime
                End If
            End If
        Next
        TestLog "  " & IIf(vLock = adLockReadOnly, "read-only", "optimistic") & ": " & rs.RecordCount & " rows, best " & _
            Format$(dblBest * 1000000# / rs.RecordCount, "0.000") & ", avg " & Format$(dblTotal / 7 * 1000000# / rs.RecordCount, "0.000") & " us/row"
        rs.Close
    Next
    cn.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

Private Function pvMeasureNameLoop(rs As ADODB.Recordset) As Double
    Dim cyFreq          As Currency
    Dim cyStart         As Currency
    Dim sData           As String
    Dim cyEnd           As Currency

    Call QueryPerformanceFrequency(cyFreq)
    Call QueryPerformanceCounter(cyStart)
    rs.MoveFirst
    Do While Not rs.EOF
        sData = rs!Name.Value
        rs.MoveNext
    Loop
    Call QueryPerformanceCounter(cyEnd)
    pvMeasureNameLoop = (cyEnd - cyStart) / cyFreq
End Function

'--- us/row reading the Name column only of rs filtered and sorted: moves alone, MoveFirst/MoveNext twice, GetRows
Private Function pvMeasureNameScan(rs As ADODB.Recordset, ByVal sFilter As String, ByVal sSort As String) As String
    Dim dblTimer        As Double
    Dim lCount          As Long
    Dim oName           As ADODB.Field
    Dim lPass           As Long
    Dim vValue          As Variant

    dblTimer = Timer
    If LenB(sFilter) <> 0 Then
        rs.Filter = sFilter
    Else
        rs.Filter = adFilterNone
    End If
    rs.Sort = sSort
    rs.CacheSize = 1
    lCount = rs.RecordCount
    Set oName = rs.Fields("Name")
    pvMeasureNameScan = "filter '" & sFilter & "' sort '" & sSort & "': " & lCount & " rows, view " & Format$(Timer - dblTimer, "0.000") & _
        " s, move " & Format$(pvScanRecordset(rs, ReadFields:=False) * 1000000# / lCount, "0.0")
    For lPass = 1 To 2
        dblTimer = Timer
        rs.MoveFirst
        Do While Not rs.EOF
            vValue = oName.Value
            rs.MoveNext
        Loop
        pvMeasureNameScan = pvMeasureNameScan & ", Name pass " & lPass & " " & Format$((Timer - dblTimer) * 1000000# / lCount, "0.0")
    Next
    dblTimer = Timer
    rs.MoveFirst
    vValue = rs.GetRows(adGetRowsRest, , "Name")
    pvMeasureNameScan = pvMeasureNameScan & ", GetRows " & Format$((Timer - dblTimer) * 1000000# / lCount, "0.0")
    rs.CacheSize = 100
    dblTimer = Timer
    rs.MoveFirst
    Do While Not rs.EOF
        vValue = oName.Value
        rs.MoveNext
    Loop
    pvMeasureNameScan = pvMeasureNameScan & ", CacheSize 100: Name " & Format$((Timer - dblTimer) * 1000000# / lCount, "0.0")
    dblTimer = Timer
    rs.MoveFirst
    vValue = rs.GetRows(adGetRowsRest, , "Name")
    pvMeasureNameScan = pvMeasureNameScan & ", GetRows " & Format$((Timer - dblTimer) * 1000000# / lCount, "0.0") & " us/row"
    rs.CacheSize = 1
End Function

'--- seconds for a MoveFirst/MoveNext loop to EOF, optionally reading every field of every row
Private Function pvScanRecordset(rs As ADODB.Recordset, ByVal ReadFields As Boolean) As Double
    Dim dblTimer        As Double
    Dim oField          As ADODB.Field
    Dim vValue          As Variant

    dblTimer = Timer
    If Not (rs.BOF And rs.EOF) Then
        rs.MoveFirst
    End If
    Do While Not rs.EOF
        If ReadFields Then
            For Each oField In rs.Fields
                vValue = oField.Value
            Next
        End If
        rs.MoveNext
    Loop
    pvScanRecordset = Timer - dblTimer
End Function
'--- customer data exported by test\export-ucsdb.ps1, skipped when test\test_db2.db is missing
Private Sub TestRealData()
    Const FUNC_NAME     As String = "TestRealData"
    Dim sFile           As String
    Dim cn              As ADODB.Connection
    Dim vTable          As Variant

    On Error GoTo EH
    TestBegin FUNC_NAME
    sFile = App.Path & "\test_db2.db"
    If LenB(Dir$(sFile)) = 0 Then
        TestLog "  skipped: no " & sFile
        Exit Sub
    End If
    Set cn = pvOpenConnection(sFile, ReadOnly:=True)
    For Each vTable In Array("contragents", "documents")
        pvScanRealTable cn, CStr(vTable), adUseServer
        pvScanRealTable cn, CStr(vTable), adUseClient
    Next
    cn.Close
    Exit Sub
EH:
    TestError FUNC_NAME
End Sub

'--- reads every field of every row and checks the non-NULL count against SQLite
Private Sub pvScanRealTable(cn As ADODB.Connection, sTable As String, ByVal eLocation As ADODB.CursorLocationEnum)
    Dim dblTimer        As Double
    Dim rs              As ADODB.Recordset
    Dim sSql            As String
    Dim lIdx            As Long
    Dim dblExpected     As Double
    Dim dblValues       As Double
    Dim oField          As ADODB.Field
    Dim vValue          As Variant
    Dim sLabel          As String

    sLabel = "  " & sTable & IIf(eLocation = adUseClient, " client", " server")
    dblTimer = Timer
    Set rs = New ADODB.Recordset
    rs.CursorLocation = eLocation
    rs.Open sTable, cn, adOpenStatic, adLockReadOnly, adCmdTableDirect
    AssertEqual pvQueryValue(cn, "SELECT count(*) FROM " & sTable), rs.RecordCount, sTable & " RecordCount"
    TestLog sLabel & " open: " & Format$(Timer - dblTimer, "0.00") & " s, " & rs.Fields.Count & " fields, " & rs.RecordCount & " rows, private bytes " & pvGetPrivateMB() & " MB"
    For lIdx = 0 To rs.Fields.Count - 1
        sSql = sSql & IIf(lIdx > 0, " + ", vbNullString) & "count(""" & rs.Fields(lIdx).Name & """)"
    Next
    dblExpected = pvQueryValue(cn, "SELECT " & sSql & " FROM " & sTable)
    dblTimer = Timer
    rs.CacheSize = 100
    Do While Not rs.EOF
        For Each oField In rs.Fields
            vValue = oField.Value
            If Not IsNull(vValue) Then
                dblValues = dblValues + 1
            End If
        Next
        rs.MoveNext
    Loop
    AssertEqual dblExpected, dblValues, sTable & " non-NULL values"
    TestLog sLabel & " scan: " & Format$(Timer - dblTimer, "0.00") & " s, private bytes " & pvGetPrivateMB() & " MB"
    rs.Close
End Sub

Private Sub pvCreatePerfDb(sFile As String, ByVal lRows As Long, ByVal lColumns As Long)
    Dim sCols           As String
    Dim sValues         As String
    Dim lIdx            As Long
    Dim hDb             As LongPtr

    For lIdx = 1 To lColumns
        Select Case lIdx Mod 4
        Case 0
            sCols = sCols & ", c" & lIdx & " INTEGER"
            sValues = sValues & ", i * " & lIdx
        Case 1
            sCols = sCols & ", c" & lIdx & " VARCHAR(20)"
            sValues = sValues & ", 'text ' || i || '/" & lIdx & "'"
        Case 2
            sCols = sCols & ", c" & lIdx & " REAL"
            sValues = sValues & ", i / " & lIdx & ".0"
        Case 3
            sCols = sCols & ", c" & lIdx & " DATE"
            sValues = sValues & ", date('2020-01-01', '+' || (i % 3000) || ' days')"
        End Select
    Next
    hDb = SqliteOpen(sFile, False)
    SqliteExec hDb, "CREATE TABLE p (id INTEGER PRIMARY KEY" & sCols & ");" & _
        "WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i + 1 FROM n WHERE i < " & lRows & ") " & _
        "INSERT INTO p SELECT i" & sValues & " FROM n"
    SqliteClose hDb
End Sub

Private Sub pvLogMemory(sText As String)
    Dim aCounters(0 To 10) As Long

    aCounters(0) = 44
    If GetProcessMemoryInfo(GetCurrentProcess(), aCounters(0), 44) <> 0 Then
        TestLog sText & ": private " & Format$(aCounters(10) / 1048576, "0.0") & " MB, working set " & Format$(aCounters(3) / 1048576, "0.0") & " MB"
    End If
End Sub

Private Function pvGetPrivateMB() As Long
    Dim aCounters(0 To 10) As Long

    aCounters(0) = 44
    If GetProcessMemoryInfo(GetCurrentProcess(), aCounters(0), 44) <> 0 Then
        pvGetPrivateMB = aCounters(10) \ 1048576
    End If
End Function

Private Sub pvAssertField(oField As ADODB.Field, ByVal eType As DataTypeEnum, ByVal lSize As Long)
    AssertEqual eType, oField.Type, oField.Name & ".Type"
    If lSize >= 0 Then
        AssertEqual lSize, oField.DefinedSize, oField.Name & ".DefinedSize"
    End If
End Sub

Private Function pvBookmarkOf(rs As ADODB.Recordset, ByVal lId As Long) As Variant
    Dim vSaved          As Variant

    vSaved = rs.Bookmark
    rs.MoveFirst
    rs.Find "id = " & lId
    pvBookmarkOf = rs.Bookmark
    rs.Bookmark = vSaved
End Function

Private Function pvTryFieldValue(rs As ADODB.Recordset, sName As String) As Variant
    On Error GoTo EH
    pvTryFieldValue = rs.Fields(sName).Value
    Exit Function
EH:
    pvTryFieldValue = "<error &H" & Hex$(Err.Number) & " " & Err.Description & ">"
End Function

Private Sub pvExecuteRaw(sFile As String, sSql As String)
    Dim hDb             As LongPtr

    hDb = SqliteOpen(sFile, False)
    SqliteExec hDb, sSql
    SqliteClose hDb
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

'--- page_size of sFile made anew through a connection with sOptions and a first table, with journal_mode
Private Function pvMeasureNewPageSize(sFile As String, sOptions As String, Optional ByVal WithJournalMode As Boolean) As String
    Dim cn              As ADODB.Connection

    pvDeleteFile sFile
    pvDeleteFile sFile & "-wal"
    pvDeleteFile sFile & "-shm"
    Set cn = SqliteOpenConnection("Data Source=""" & sFile & """" & sOptions)
    cn.Execute "CREATE TABLE t (v INTEGER)", , adExecuteNoRecords
    pvMeasureNewPageSize = pvQueryValue(cn, "PRAGMA page_size") & vbNullString
    If WithJournalMode Then
        pvMeasureNewPageSize = pvMeasureNewPageSize & "|" & pvQueryValue(cn, "PRAGMA journal_mode")
    End If
    cn.Close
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

Private Function pvTryProperty(oField As ADODB.Field, sName As String) As String
    On Error GoTo EH
    pvTryProperty = oField.Properties(sName).Value & vbNullString
    Exit Function
EH:
    pvTryProperty = "<error &H" & Hex$(Err.Number) & ">"
End Function

Private Function pvFieldProps(oField As ADODB.Field) As String
    pvFieldProps = pvTryProperty(oField, "ColumnType") & "|" & pvTryProperty(oField, "OriginalDataType") & "|" & pvTryProperty(oField, "DEFAULTVALUE") & "|" & _
        pvTryProperty(oField, "ISUNIQUE") & "|" & pvTryProperty(oField, "KEYCOLUMN") & "|" & pvTryProperty(oField, "BASETABLENAME")
End Function
Private Function pvQueryValue(cn As ADODB.Connection, sSql As String) As Variant
    Dim rs              As ADODB.Recordset

    Set rs = cn.Execute(sSql)
    pvQueryValue = rs.Fields(0).Value
    rs.Close
End Function

Private Function pvFilterError(rs As ADODB.Recordset, sFilter As String) As String
    On Error GoTo EH
    rs.Filter = sFilter
    Exit Function
EH:
    pvFilterError = "&H" & Hex$(Err.Number) & " " & Err.Description
    TestLog "  expected error: " & pvFilterError
End Function

Private Function pvUpdateError(rs As ADODB.Recordset) As String
    On Error GoTo EH
    rs.Update
    Exit Function
EH:
    pvUpdateError = "&H" & Hex$(Err.Number) & " " & Err.Description
    TestLog "  expected error: " & pvUpdateError
End Function

'--- values of a field in lCount rows from the current one on, joined by |
Private Function pvFieldValues(rs As ADODB.Recordset, sField As String, ByVal lCount As Long) As String
    Dim lIdx            As Long

    For lIdx = 1 To lCount
        If rs.EOF Then
            Exit For
        End If
        pvFieldValues = pvFieldValues & IIf(lIdx > 1, "|", vbNullString) & rs.Fields(sField).Value
        rs.MoveNext
    Next
End Function

Private Function pvFindError(rs As ADODB.Recordset, sCriteria As String) As String
    On Error GoTo EH
    rs.MoveFirst
    rs.Find sCriteria
    Exit Function
EH:
    pvFindError = "&H" & Hex$(Err.Number) & " " & Err.Description
End Function

Private Function pvResyncError(rs As ADODB.Recordset) As String
    On Error GoTo EH
    rs.Resync adAffectCurrent, adResyncAllValues
    Exit Function
EH:
    pvResyncError = "&H" & Hex$(Err.Number) & " " & Err.Description
End Function

'--- field count, then name:value pairs of two fields for each row
Private Function pvSchemaInfo(cn As ADODB.Connection, ByVal eSchema As SchemaEnum, sName As String, sValue As String, Optional Restrictions As Variant) As String
    Dim rs              As ADODB.Recordset

    On Error GoTo EH
    If IsMissing(Restrictions) Then
        Set rs = cn.OpenSchema(eSchema)
    Else
        Set rs = cn.OpenSchema(eSchema, Restrictions)
    End If
    pvSchemaInfo = rs.Fields.Count
    Do While Not rs.EOF
        pvSchemaInfo = pvSchemaInfo & "|" & rs.Fields(sName).Value & ":" & rs.Fields(sValue).Value
        rs.MoveNext
    Loop
    rs.Close
    Exit Function
EH:
    pvSchemaInfo = "&H" & Hex$(Err.Number) & " " & Err.Description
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

Private Function pvOpenConnection(sFile As String, Optional ByVal ReadOnly As Boolean) As ADODB.Connection
    Set pvOpenConnection = SqliteOpenConnection("Data Source=""" & sFile & """" & IIf(ReadOnly, ";Mode=Read", vbNullString))
End Function

Private Function pvOpenError(sConnStr As String) As String
    Dim cn              As ADODB.Connection

    On Error GoTo EH
    Set cn = SqliteOpenConnection(sConnStr)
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

'--- arguments in sText split as CommandLineToArgvW does, "quoted" ones may hold spaces
Private Function SplitArgs(sText As String) As String()
    Dim sCmdLine        As String
    Dim lCount          As Long
    Dim lArgvPtr        As LongPtr
    Dim aArgs()         As String
    Dim lIdx            As Long

    '--- the first item is parsed as the program name with other rules
    sCmdLine = "x " & sText
    lArgvPtr = CommandLineToArgv(StrPtr(sCmdLine), lCount)
    aArgs = Split(vbNullString)
    If lArgvPtr <> NULL_PTR Then
        If lCount > 1 Then
            ReDim aArgs(0 To lCount - 2) As String
            For lIdx = 1 To lCount - 1
                aArgs(lIdx - 1) = ToString(PeekPtr(lArgvPtr + lIdx * PTR_SIZE))
            Next
        End If
        Call LocalFree(lArgvPtr)
    End If
    SplitArgs = aArgs
End Function

'--- the /name switch is given
Private Function pvHasArg(aArgs() As String, sName As String) As Boolean
    Dim lIdx            As Long

    For lIdx = 0 To UBound(aArgs)
        If StrComp(aArgs(lIdx), "/" & sName, vbTextCompare) = 0 Then
            pvHasArg = True
            Exit Function
        End If
    Next
End Function

'--- value of a /name:value argument, empty when the argument is missing
Private Function pvGetArgValue(aArgs() As String, sName As String) As String
    Dim lIdx            As Long

    For lIdx = 0 To UBound(aArgs)
        If StrComp(Left$(aArgs(lIdx), Len(sName) + 2), "/" & sName & ":", vbTextCompare) = 0 Then
            pvGetArgValue = Mid$(aArgs(lIdx), Len(sName) + 3)
            Exit Function
        End If
    Next
End Function
