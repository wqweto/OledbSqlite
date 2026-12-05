VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cOsqFts"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=========================================================================
'
' OledbSqlite
' Full-text indexes of a connection for 'MATCH(query)' filters: an FTS3/4/5
' table of the database with content= the filtered table and the column,
' else a FTS4 index in temp filled from the column, kept in sync with the
' writes of this connection by temp triggers and refilled after other
' connections commit (data_version)
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "cOsqFts"

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const STR_TEMP_PREFIX           As String = "osq_fts_"
Private Const STR_TEMP_COLUMN           As String = "c"

Private Type UcsOsqFtsIndex
    TableSql                    As String
    ColumnSql                   As String
    KeySql                      As String
    FtsSql                      As String
    MatchSql                    As String
    TempName                    As String
    Schema                      As String
    Rowid                       As String
    Track                       As Boolean
    DataVersion                 As Variant
End Type

Private m_hDb                       As LongPtr
Private m_aIndexes()                As UcsOsqFtsIndex
Private m_lIndexCount               As Long
Private m_lNextTemp                 As Long

'=========================================================================
' Error management
'=========================================================================

Private Sub RaiseError(sFunction As String)
    PopRaiseError PushError, STR_MODULE_NAME, sFunction
End Sub

'=========================================================================
' Methods
'=========================================================================

Friend Sub frInit(ByVal hDb As LongPtr)
    m_hDb = hDb
End Sub

'--- condition matching sTableSql rows whose column sColumnSql matches the FTS query in parameter sParam,
'--- sSchema and sTable name a base table (empty for a temp snapshot), bTrack keeps a temp index in sync with writes
Friend Function frGetMatchExpr(sSchema As String, sTable As String, sTableSql As String, sRowid As String, sColumn As String, sColumnSql As String, _
            ByVal bTrack As Boolean, sParam As String) As String
    Const FUNC_NAME     As String = "frGetMatchExpr"
    Dim lIdx            As Long

    On Error GoTo EH
    lIdx = pvFindIndex(sTableSql, sColumnSql)
    If lIdx < 0 Then
        lIdx = pvAddIndex(sSchema, sTable, sTableSql, sRowid, sColumn, sColumnSql, bTrack)
    End If
    pvRefreshIndex lIdx
    With m_aIndexes(lIdx)
        frGetMatchExpr = .KeySql & " IN (SELECT rowid FROM " & .FtsSql & " WHERE " & .MatchSql & " MATCH " & sParam & ")"
    End With
    Exit Function
EH:
    RaiseError FUNC_NAME
End Function

'--- drops the temp indexes over sTableSql (a snapshot going away), called from Class_Terminate so no error handler
Friend Sub frDropIndexes(sTableSql As String)
    Dim lIdx            As Long

    For lIdx = 0 To m_lIndexCount - 1
        With m_aIndexes(lIdx)
            If .TableSql = sTableSql Then
                If LenB(.TempName) <> 0 Then
                    SqliteExecQuiet m_hDb, "DROP TABLE IF EXISTS " & .FtsSql
                End If
                .TableSql = vbNullString
                .ColumnSql = vbNullString
            End If
        End With
    Next
End Sub

Private Function pvFindIndex(sTableSql As String, sColumnSql As String) As Long
    Dim lIdx            As Long

    For lIdx = 0 To m_lIndexCount - 1
        If m_aIndexes(lIdx).TableSql = sTableSql And m_aIndexes(lIdx).ColumnSql = sColumnSql Then
            pvFindIndex = lIdx
            Exit Function
        End If
    Next
    pvFindIndex = -1
End Function

Private Function pvAddIndex(sSchema As String, sTable As String, sTableSql As String, sRowid As String, sColumn As String, sColumnSql As String, _
            ByVal bTrack As Boolean) As Long
    Dim uIndex          As UcsOsqFtsIndex
    Dim bFound          As Boolean

    uIndex.TableSql = sTableSql
    uIndex.ColumnSql = sColumnSql
    uIndex.Schema = sSchema
    uIndex.Rowid = sRowid
    uIndex.Track = bTrack
    If LenB(sSchema) <> 0 Then
        bFound = pvFindExisting(sSchema, sTable, sColumn, uIndex)
    End If
    If Not bFound Then
        uIndex.TempName = STR_TEMP_PREFIX & m_lNextTemp
        m_lNextTemp = m_lNextTemp + 1
        uIndex.KeySql = sRowid
        uIndex.FtsSql = "temp." & QuoteIdentifier(uIndex.TempName)
        uIndex.MatchSql = STR_TEMP_COLUMN
    End If
    If m_lIndexCount = 0 Then
        ReDim m_aIndexes(0 To 3) As UcsOsqFtsIndex
    ElseIf m_lIndexCount > UBound(m_aIndexes) Then
        ReDim Preserve m_aIndexes(0 To 2 * m_lIndexCount) As UcsOsqFtsIndex
    End If
    m_aIndexes(m_lIndexCount) = uIndex
    pvAddIndex = m_lIndexCount
    m_lIndexCount = m_lIndexCount + 1
End Function

'--- an FTS table of sSchema with content=sTable that has column sColumn, skipped when its module is not compiled in
Private Function pvFindExisting(sSchema As String, sTable As String, sColumn As String, uIndex As UcsOsqFtsIndex) As Boolean
    Const FUNC_NAME     As String = "pvFindExisting"
    Dim hStmt           As LongPtr
    Dim sName           As String
    Dim sFtsColumn      As String
    Dim sContentRowid   As String
    Dim sFtsSql         As String
    Dim hProbe          As LongPtr

    On Error GoTo EH
    hStmt = SqlitePrepare(m_hDb, "SELECT name, sql FROM " & QuoteIdentifier(sSchema) & ".sqlite_master WHERE type = 'table' AND sql LIKE 'CREATE VIRTUAL TABLE%'")
    Do While SqliteStep(m_hDb, hStmt)
        sName = SqliteColumnText(hStmt, 0)
        If pvParseFtsTable(SqliteColumnText(hStmt, 1), sTable, sColumn, sFtsColumn, sContentRowid) Then
            sFtsSql = QuoteIdentifier(sSchema) & "." & QuoteIdentifier(sName)
            hProbe = SqliteTryPrepare(m_hDb, "SELECT rowid FROM " & sFtsSql & " WHERE " & QuoteIdentifier(sFtsColumn) & " MATCH 'x' LIMIT 0")
            If hProbe <> 0 Then
                SqliteFinalize hProbe
                uIndex.FtsSql = sFtsSql
                uIndex.MatchSql = QuoteIdentifier(sFtsColumn)
                uIndex.KeySql = uIndex.Rowid
                If LenB(sContentRowid) <> 0 Then
                    uIndex.KeySql = QuoteIdentifier(sContentRowid)
                End If
                If TraceEnabled() Then
                    TraceLog "    fts " & sFtsSql & " for " & uIndex.TableSql & "." & uIndex.ColumnSql
                End If
                pvFindExisting = True
                Exit Do
            End If
        End If
    Loop
    SqliteFinalize hStmt
    Exit Function
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Function

'--- CREATE VIRTUAL TABLE ... USING fts3/4/5(...) with content=sTable and an indexed column sColumn
Private Function pvParseFtsTable(sSql As String, sTable As String, sColumn As String, sFtsColumn As String, sContentRowid As String) As Boolean
    Dim lPos            As Long
    Dim lOpen           As Long
    Dim sModule         As String
    Dim aArgs()         As String
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim lNext           As Long
    Dim sName           As String
    Dim sValue          As String
    Dim bContent        As Boolean

    sFtsColumn = vbNullString
    sContentRowid = vbNullString
    lPos = InStr(1, sSql, " USING ", vbTextCompare)
    lOpen = InStr(lPos + 1, sSql, "(")
    If lPos = 0 Or lOpen = 0 Then
        Exit Function
    End If
    sModule = LCase$(Trim$(Mid$(sSql, lPos + 7, lOpen - lPos - 7)))
    If sModule <> "fts3" And sModule <> "fts4" And sModule <> "fts5" Then
        Exit Function
    End If
    lCount = pvSplitArgs(Mid$(sSql, lOpen + 1, InStrRev(sSql, ")") - lOpen - 1), aArgs)
    For lIdx = 0 To lCount - 1
        lNext = 1
        sName = pvReadToken(aArgs(lIdx), lNext)
        If Mid$(LTrim$(Mid$(aArgs(lIdx), lNext)), 1, 1) = "=" Then
            lNext = InStr(lNext, aArgs(lIdx), "=") + 1
            sValue = pvReadToken(aArgs(lIdx), lNext)
            Select Case LCase$(sName)
            Case "content"
                bContent = (LenB(sValue) <> 0 And StrComp(sValue, sTable, vbTextCompare) = 0)
            Case "content_rowid"
                sContentRowid = sValue
            End Select
        ElseIf StrComp(sName, sColumn, vbTextCompare) = 0 Then
            If InStr(1, Mid$(aArgs(lIdx), lNext), "UNINDEXED", vbTextCompare) = 0 Then
                sFtsColumn = sName
            End If
        End If
    Next
    pvParseFtsTable = (bContent And LenB(sFtsColumn) <> 0)
End Function

'--- splits sText on commas outside quotes and parentheses, returns the number of parts
Private Function pvSplitArgs(sText As String, aArgs() As String) As Long
    Dim lIdx            As Long
    Dim sChar           As String
    Dim sClose          As String
    Dim lDepth          As Long
    Dim lStart          As Long

    ReDim aArgs(0 To 7) As String
    lStart = 1
    For lIdx = 1 To Len(sText) + 1
        sChar = Mid$(sText, lIdx, 1)
        If LenB(sClose) <> 0 Then
            If sChar = sClose Then
                sClose = vbNullString
            End If
        ElseIf sChar = """" Or sChar = "'" Or sChar = "`" Then
            sClose = sChar
        ElseIf sChar = "[" Then
            sClose = "]"
        ElseIf sChar = "(" Then
            lDepth = lDepth + 1
        ElseIf sChar = ")" Then
            lDepth = lDepth - 1
        ElseIf (sChar = "," And lDepth = 0) Or lIdx > Len(sText) Then
            If pvSplitArgs > UBound(aArgs) Then
                ReDim Preserve aArgs(0 To 2 * pvSplitArgs) As String
            End If
            aArgs(pvSplitArgs) = Trim$(Mid$(sText, lStart, lIdx - lStart))
            pvSplitArgs = pvSplitArgs + 1
            lStart = lIdx + 1
        End If
    Next
End Function

'--- identifier or literal at lPos (quotes removed), lPos moves past it
Private Function pvReadToken(sText As String, lPos As Long) As String
    Dim sChar           As String
    Dim sClose          As String

    Do While Mid$(sText, lPos, 1) = " "
        lPos = lPos + 1
    Loop
    sChar = Mid$(sText, lPos, 1)
    Select Case sChar
    Case """", "'", "`"
        sClose = sChar
    Case "["
        sClose = "]"
    End Select
    If LenB(sClose) <> 0 Then
        lPos = lPos + 1
        Do While lPos <= Len(sText)
            sChar = Mid$(sText, lPos, 1)
            lPos = lPos + 1
            If sChar = sClose Then
                If Mid$(sText, lPos, 1) <> sClose Or sClose = "]" Then
                    Exit Function
                End If
                lPos = lPos + 1
            End If
            pvReadToken = pvReadToken & sChar
        Loop
        Exit Function
    End If
    Do While lPos <= Len(sText)
        sChar = Mid$(sText, lPos, 1)
        If InStr(" =(),", sChar) > 0 Then
            Exit Do
        End If
        pvReadToken = pvReadToken & sChar
        lPos = lPos + 1
    Loop
End Function

'--- (re)creates a temp index that went away (a rolled back transaction) and refills it after other connections committed
Private Sub pvRefreshIndex(ByVal lIdx As Long)
    Dim vVersion        As Variant

    With m_aIndexes(lIdx)
        If LenB(.TempName) = 0 Then
            Exit Sub
        End If
        If IsEmpty(SqliteQueryValue(m_hDb, "SELECT 1 FROM temp.sqlite_master WHERE type = 'table' AND name = " & QuoteString(.TempName))) Then
            pvCreateTempIndex lIdx
        ElseIf LenB(.Schema) <> 0 Then
            vVersion = pvGetDataVersion(.Schema)
            If vVersion <> .DataVersion Then
                SqliteExec m_hDb, "DELETE FROM " & .FtsSql
                pvFillTempIndex lIdx
            End If
        End If
    End With
End Sub

Private Sub pvCreateTempIndex(ByVal lIdx As Long)
    Dim sInsert         As String
    Dim sDelete         As String

    With m_aIndexes(lIdx)
        '--- unicode61 folds case beyond ASCII, the default tokenizer when it is not compiled in
        SqliteExecQuiet m_hDb, "CREATE VIRTUAL TABLE " & .FtsSql & " USING fts4(" & STR_TEMP_COLUMN & ", tokenize=unicode61)"
        If IsEmpty(SqliteQueryValue(m_hDb, "SELECT 1 FROM temp.sqlite_master WHERE type = 'table' AND name = " & QuoteString(.TempName))) Then
            SqliteExec m_hDb, "CREATE VIRTUAL TABLE " & .FtsSql & " USING fts4(" & STR_TEMP_COLUMN & ")"
        End If
        If .Track Then
            sInsert = "INSERT INTO " & QuoteIdentifier(.TempName) & "(docid, " & STR_TEMP_COLUMN & ") VALUES (new." & .Rowid & ", new." & .ColumnSql & ");"
            sDelete = "DELETE FROM " & QuoteIdentifier(.TempName) & " WHERE docid = old." & .Rowid & ";"
            SqliteExec m_hDb, "CREATE TEMP TRIGGER " & QuoteIdentifier(.TempName & "_i") & " AFTER INSERT ON " & .TableSql & " BEGIN " & sInsert & " END;" & _
                "CREATE TEMP TRIGGER " & QuoteIdentifier(.TempName & "_d") & " AFTER DELETE ON " & .TableSql & " BEGIN " & sDelete & " END;" & _
                "CREATE TEMP TRIGGER " & QuoteIdentifier(.TempName & "_u") & " AFTER UPDATE ON " & .TableSql & " BEGIN " & sDelete & " " & sInsert & " END"
        End If
    End With
    pvFillTempIndex lIdx
End Sub

Private Sub pvFillTempIndex(ByVal lIdx As Long)
    Dim dblStart        As Double
    Dim dblRows         As Double

    dblStart = Timer
    With m_aIndexes(lIdx)
        If LenB(.Schema) <> 0 Then
            .DataVersion = pvGetDataVersion(.Schema)
        End If
        dblRows = SqliteExec(m_hDb, "INSERT INTO " & .FtsSql & "(docid, " & STR_TEMP_COLUMN & ") SELECT " & .Rowid & ", " & .ColumnSql & " FROM " & .TableSql & _
            " WHERE " & .ColumnSql & " IS NOT NULL")
        If TraceEnabled() Then
            TraceLog "    fts " & .FtsSql & " for " & .TableSql & "." & .ColumnSql & ": " & dblRows & " rows, " & Format$(Timer - dblStart, "0.000") & " s"
        End If
    End With
End Sub

Private Function pvGetDataVersion(sSchema As String) As Variant
    pvGetDataVersion = SqliteQueryValue(m_hDb, "PRAGMA " & QuoteIdentifier(sSchema) & ".data_version")
End Function
