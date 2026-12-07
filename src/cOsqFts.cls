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
' Full-text indexes of a connection for 'MATCH(query)' filters, one set per
' table: FTS3/4/5 tables of the database with content= the filtered table,
' else a single index in temp over all text columns (FTS5 when compiled
' in, else FTS4), kept in sync with the writes of this connection by temp
' triggers and refilled after other connections commit (data_version).
' Temp names carry the object address, so data sources sharing a handle
' (hDB) do not collide, and frDropAll removes them on close.
' A query on several columns matches its words in any of them: an FTS5
' column filter {c1 c2} : (query), FTS4 terms as in (c1:aaa OR c2:aaa).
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
Private Const STR_PHRASE_BREAKS         As String = " ():*"""

Private Type UcsOsqFtsIndex
    TableSql                    As String
    Schema                      As String
    Rowid                       As String
    Track                       As Boolean
    ColumnCount                 As Long
    ColumnSql()                 As String
    Sources()                   As Long
    MatchNames()                As String
    SourceCount                 As Long
    FtsSql()                    As String
    KeySql()                    As String
    TableMatchSql()             As String
    SourceColumns()             As Long
    IsFts5()                    As Boolean
    TempName                    As String
    TempUsed                    As Boolean
    DataVersion                 As Variant
End Type

Private m_hDb                       As LongPtr
Private m_bFts5                     As Boolean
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
    m_bFts5 = (SqliteQueryValue(m_hDb, "SELECT sqlite_compileoption_used('ENABLE_FTS5')") = 1)
End Sub

'--- condition matching sTableSql rows with the words of FTS query sQuery (rewritten for the index, bound to parameter sParam)
'--- in any of the lWantedCount columns aWanted, aNames and aColumnSql have the lColumnCount columns (empty name when not text)
Friend Function frGetMatchExpr(sSchema As String, sTable As String, sTableSql As String, sRowid As String, aNames() As String, aColumnSql() As String, _
            ByVal lColumnCount As Long, aWanted() As Long, ByVal lWantedCount As Long, ByVal bTrack As Boolean, sQuery As String, sParam As String) As String
    Const FUNC_NAME     As String = "frGetMatchExpr"
    Dim lIdx            As Long
    Dim aSeen()         As Boolean
    Dim lCount          As Long
    Dim lSource         As Long
    Dim sLeft           As String

    On Error GoTo EH
    lIdx = pvFindIndex(sTableSql)
    If lIdx < 0 Then
        lIdx = pvAddIndex(sSchema, sTable, sTableSql, sRowid, aNames, aColumnSql, lColumnCount, bTrack)
    End If
    lSource = pvGetSource(lIdx, aWanted, lWantedCount, aSeen, lCount)
    If lSource < 0 Then
        frGetMatchExpr = "0"
        Exit Function
    End If
    sLeft = pvBuildMatch(lIdx, lSource, aSeen, lCount, sQuery)
    '--- the temp index is built when a query first needs it
    If lSource = 0 Then
        m_aIndexes(lIdx).TempUsed = True
    End If
    pvRefreshIndex lIdx
    With m_aIndexes(lIdx)
        frGetMatchExpr = .KeySql(lSource) & " IN (SELECT rowid FROM " & .FtsSql(lSource) & " WHERE " & sLeft & " MATCH " & sParam & ")"
    End With
    Exit Function
EH:
    RaiseError FUNC_NAME
End Function

'--- drops every temp index with its triggers, the handle may stay open for others, called from Class_Terminate so no error handler
Friend Sub frDropAll()
    Dim lIdx            As Long

    For lIdx = 0 To m_lIndexCount - 1
        With m_aIndexes(lIdx)
            If .TempUsed Then
                If .Track Then
                    SqliteExecQuiet m_hDb, "DROP TRIGGER IF EXISTS temp." & QuoteIdentifier(.TempName & "_i") & ";DROP TRIGGER IF EXISTS temp." & _
                        QuoteIdentifier(.TempName & "_d") & ";DROP TRIGGER IF EXISTS temp." & QuoteIdentifier(.TempName & "_u")
                End If
                SqliteExecQuiet m_hDb, "DROP TABLE IF EXISTS " & .FtsSql(0)
                .TempUsed = False
            End If
        End With
    Next
End Sub

'--- recreates the temp index of sTableSql gone away or refills it when stale (a chapter of a filter set before)
Friend Sub frRefreshIndex(sTableSql As String)
    Const FUNC_NAME     As String = "frRefreshIndex"
    Dim lIdx            As Long

    On Error GoTo EH
    lIdx = pvFindIndex(sTableSql)
    If lIdx >= 0 Then
        pvRefreshIndex lIdx
    End If
    Exit Sub
EH:
    RaiseError FUNC_NAME
End Sub

'--- drops the temp index over sTableSql (a snapshot going away), called from Class_Terminate so no error handler
Friend Sub frDropIndexes(sTableSql As String)
    Dim lIdx            As Long

    For lIdx = 0 To m_lIndexCount - 1
        With m_aIndexes(lIdx)
            If .TableSql = sTableSql Then
                If .TempUsed Then
                    SqliteExecQuiet m_hDb, "DROP TABLE IF EXISTS " & .FtsSql(0)
                End If
                .TableSql = vbNullString
            End If
        End With
    Next
End Sub

'--- DROP statements of the FTS tables of sSchema with content=sTable, these go away with the table
Friend Function frBuildDropSql(sSchema As String, sTable As String) As String
    Const FUNC_NAME     As String = "frBuildDropSql"
    Dim hStmt           As LongPtr
    Dim aFtsColumns()   As String
    Dim sContentRowid   As String
    Dim bFts5           As Boolean

    On Error GoTo EH
    hStmt = SqlitePrepare(m_hDb, "SELECT name, sql FROM " & QuoteIdentifier(sSchema) & ".sqlite_master WHERE type = 'table' AND sql LIKE 'CREATE VIRTUAL TABLE%'")
    Do While SqliteStep(m_hDb, hStmt)
        If pvParseFtsTable(SqliteColumnText(hStmt, 1), sTable, aFtsColumns, sContentRowid, bFts5) > 0 Then
            frBuildDropSql = frBuildDropSql & ";DROP TABLE IF EXISTS " & QuoteIdentifier(sSchema) & "." & QuoteIdentifier(SqliteColumnText(hStmt, 0))
        End If
    Loop
    SqliteFinalize hStmt
    Exit Function
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Function

Private Function pvFindIndex(sTableSql As String) As Long
    Dim lIdx            As Long

    For lIdx = 0 To m_lIndexCount - 1
        If m_aIndexes(lIdx).TableSql = sTableSql Then
            pvFindIndex = lIdx
            Exit Function
        End If
    Next
    pvFindIndex = -1
End Function

'--- source 0 is the temp index of all text columns, sources from 1 on are FTS tables of the database
Private Function pvAddIndex(sSchema As String, sTable As String, sTableSql As String, sRowid As String, aNames() As String, aColumnSql() As String, _
            ByVal lColumnCount As Long, ByVal bTrack As Boolean) As Long
    Dim uIndex          As UcsOsqFtsIndex
    Dim lCol            As Long

    uIndex.TableSql = sTableSql
    uIndex.Schema = sSchema
    uIndex.Rowid = sRowid
    uIndex.Track = bTrack
    uIndex.ColumnCount = lColumnCount
    ReDim uIndex.ColumnSql(0 To lColumnCount) As String
    ReDim uIndex.Sources(0 To lColumnCount) As Long
    ReDim uIndex.MatchNames(0 To lColumnCount, 0 To 3) As String
    ReDim uIndex.FtsSql(0 To 3) As String
    ReDim uIndex.KeySql(0 To 3) As String
    ReDim uIndex.TableMatchSql(0 To 3) As String
    ReDim uIndex.SourceColumns(0 To 3) As Long
    ReDim uIndex.IsFts5(0 To 3) As Boolean
    uIndex.SourceCount = 1
    For lCol = 0 To lColumnCount - 1
        uIndex.Sources(lCol) = -1
        If LenB(aNames(lCol)) <> 0 Then
            uIndex.Sources(lCol) = 0
            uIndex.ColumnSql(lCol) = aColumnSql(lCol)
            uIndex.MatchNames(lCol, 0) = STR_TEMP_COLUMN & lCol
            uIndex.SourceColumns(0) = uIndex.SourceColumns(0) + 1
        End If
    Next
    If uIndex.SourceColumns(0) > 0 Then
        uIndex.TempName = STR_TEMP_PREFIX & Hex$(ObjPtr(Me)) & "_" & m_lNextTemp
        m_lNextTemp = m_lNextTemp + 1
        uIndex.FtsSql(0) = "temp." & QuoteIdentifier(uIndex.TempName)
        uIndex.KeySql(0) = sRowid
        uIndex.TableMatchSql(0) = QuoteIdentifier(uIndex.TempName)
        uIndex.IsFts5(0) = m_bFts5
    End If
    If LenB(sSchema) <> 0 Then
        pvFindExisting sSchema, sTable, aNames, uIndex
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

'--- FTS tables of sSchema with content=sTable that index any of the columns aNames become sources, a column searched alone
'--- goes to the first of them, skipped when their module is not compiled in
Private Sub pvFindExisting(sSchema As String, sTable As String, aNames() As String, uIndex As UcsOsqFtsIndex)
    Const FUNC_NAME     As String = "pvFindExisting"
    Dim hStmt           As LongPtr
    Dim sName           As String
    Dim aFtsColumns()   As String
    Dim sContentRowid   As String
    Dim bFts5           As Boolean
    Dim lFtsCount       As Long
    Dim sFtsSql         As String
    Dim hProbe          As LongPtr
    Dim lSource         As Long
    Dim lIdx            As Long
    Dim lCol            As Long

    On Error GoTo EH
    hStmt = SqlitePrepare(m_hDb, "SELECT name, sql FROM " & QuoteIdentifier(sSchema) & ".sqlite_master WHERE type = 'table' AND sql LIKE 'CREATE VIRTUAL TABLE%'")
    Do While SqliteStep(m_hDb, hStmt)
        sName = SqliteColumnText(hStmt, 0)
        lFtsCount = pvParseFtsTable(SqliteColumnText(hStmt, 1), sTable, aFtsColumns, sContentRowid, bFts5)
        If lFtsCount > 0 Then
            sFtsSql = QuoteIdentifier(sSchema) & "." & QuoteIdentifier(sName)
            hProbe = SqliteTryPrepare(m_hDb, "SELECT rowid FROM " & sFtsSql & " WHERE " & QuoteIdentifier(sName) & " MATCH 'x' LIMIT 0")
            If hProbe <> 0 Then
                SqliteFinalize hProbe
                lSource = uIndex.SourceCount
                If lSource > UBound(uIndex.FtsSql) Then
                    ReDim Preserve uIndex.MatchNames(0 To uIndex.ColumnCount, 0 To 2 * lSource) As String
                    ReDim Preserve uIndex.FtsSql(0 To 2 * lSource) As String
                    ReDim Preserve uIndex.KeySql(0 To 2 * lSource) As String
                    ReDim Preserve uIndex.TableMatchSql(0 To 2 * lSource) As String
                    ReDim Preserve uIndex.SourceColumns(0 To 2 * lSource) As Long
                    ReDim Preserve uIndex.IsFts5(0 To 2 * lSource) As Boolean
                End If
                For lIdx = 0 To lFtsCount - 1
                    For lCol = 0 To uIndex.ColumnCount - 1
                        If uIndex.Sources(lCol) >= 0 Then
                            If StrComp(aNames(lCol), aFtsColumns(lIdx), vbTextCompare) = 0 Then
                                uIndex.MatchNames(lCol, lSource) = aFtsColumns(lIdx)
                                If uIndex.Sources(lCol) = 0 Then
                                    uIndex.Sources(lCol) = lSource
                                End If
                                If TraceEnabled() Then
                                    TraceLog "    fts " & sFtsSql & " for " & uIndex.TableSql & "." & uIndex.ColumnSql(lCol)
                                End If
                            End If
                        End If
                    Next
                Next
                uIndex.FtsSql(lSource) = sFtsSql
                uIndex.KeySql(lSource) = uIndex.Rowid
                If LenB(sContentRowid) <> 0 Then
                    uIndex.KeySql(lSource) = QuoteIdentifier(sContentRowid)
                End If
                uIndex.TableMatchSql(lSource) = QuoteIdentifier(sName)
                uIndex.SourceColumns(lSource) = lFtsCount
                uIndex.IsFts5(lSource) = bFts5
                uIndex.SourceCount = lSource + 1
            End If
        End If
    Loop
    SqliteFinalize hStmt
    Exit Sub
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Sub

'--- the indexed columns of CREATE VIRTUAL TABLE ... USING fts3/4/5(...) with content=sTable, 0 for any other table
Private Function pvParseFtsTable(sSql As String, sTable As String, aFtsColumns() As String, sContentRowid As String, bFts5 As Boolean) As Long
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
    Dim sNotIndexed     As String
    Dim lColumnCount    As Long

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
    bFts5 = (sModule = "fts5")
    lCount = pvSplitArgs(Mid$(sSql, lOpen + 1, InStrRev(sSql, ")") - lOpen - 1), aArgs)
    ReDim aFtsColumns(0 To lCount) As String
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
            Case "notindexed"
                sNotIndexed = sNotIndexed & "|" & LCase$(sValue) & "|"
            End Select
        ElseIf LenB(sName) <> 0 And InStr(1, Mid$(aArgs(lIdx), lNext), "UNINDEXED", vbTextCompare) = 0 Then
            aFtsColumns(lColumnCount) = sName
            lColumnCount = lColumnCount + 1
        End If
    Next
    If Not bContent Then
        Exit Function
    End If
    For lIdx = 0 To lColumnCount - 1
        If InStr(sNotIndexed, "|" & LCase$(aFtsColumns(lIdx)) & "|") = 0 Then
            aFtsColumns(pvParseFtsTable) = aFtsColumns(lIdx)
            pvParseFtsTable = pvParseFtsTable + 1
        End If
    Next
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

'--- the source of the lCount distinct columns of aWanted marked in aSeen: the first source of a column searched alone, else an FTS
'--- table of the database with all of them that can limit a query to them, else the temp index, -1 when none is a text column
Private Function pvGetSource(ByVal lIdx As Long, aWanted() As Long, ByVal lWantedCount As Long, aSeen() As Boolean, lCount As Long) As Long
    Dim lJdx            As Long
    Dim lCol            As Long
    Dim lSource         As Long
    Dim bFound          As Boolean

    pvGetSource = -1
    With m_aIndexes(lIdx)
        ReDim aSeen(0 To .ColumnCount) As Boolean
        For lJdx = 0 To lWantedCount - 1
            lCol = aWanted(lJdx)
            If .Sources(lCol) >= 0 And Not aSeen(lCol) Then
                aSeen(lCol) = True
                lCount = lCount + 1
                pvGetSource = .Sources(lCol)
            End If
        Next
        If lCount < 2 Then
            Exit Function
        End If
        For lSource = 1 To .SourceCount - 1
            bFound = True
            For lCol = 0 To .ColumnCount - 1
                If aSeen(lCol) Then
                    If LenB(.MatchNames(lCol, lSource)) = 0 Then
                        bFound = False
                    ElseIf lCount < .SourceColumns(lSource) And Not pvIsBareword(.MatchNames(lCol, lSource)) Then
                        bFound = False
                    End If
                End If
            Next
            If bFound Then
                pvGetSource = lSource
                Exit Function
            End If
        Next
    End With
    pvGetSource = 0
End Function

'--- left side of the MATCH on source lSource for the lCount columns marked in aSeen, sQuery is rewritten for the module
Private Function pvBuildMatch(ByVal lIdx As Long, ByVal lSource As Long, aSeen() As Boolean, ByVal lCount As Long, sQuery As String) As String
    Dim aColumns()      As String
    Dim lCol            As Long
    Dim lJdx            As Long

    With m_aIndexes(lIdx)
        ReDim aColumns(0 To lCount - 1) As String
        For lCol = 0 To .ColumnCount - 1
            If aSeen(lCol) Then
                aColumns(lJdx) = .MatchNames(lCol, lSource)
                lJdx = lJdx + 1
            End If
        Next
        If .IsFts5(lSource) Then
            sQuery = pvRewriteTerms(sQuery, aColumns, 0)
        End If
        If lCount = 1 Then
            pvBuildMatch = QuoteIdentifier(aColumns(0))
        ElseIf lCount < .SourceColumns(lSource) Then
            pvBuildMatch = .TableMatchSql(lSource)
            If .IsFts5(lSource) Then
                sQuery = "{" & Join(aColumns, " ") & "} : (" & sQuery & ")"
            Else
                sQuery = pvRewriteTerms(sQuery, aColumns, lCount)
            End If
        Else
            pvBuildMatch = .TableMatchSql(lSource)
        End If
    End With
End Function

'--- sQuery with its words and phrases quoted for FTS5 as in "aaa"* when lCount is 0, else limited to the lCount FTS4 columns
'--- aColumns as in (c1:aaa* OR c2:aaa*), operators, parentheses and words with a column filter of their own stay
Private Function pvRewriteTerms(sQuery As String, aColumns() As String, ByVal lCount As Long) As String
    Dim lPos            As Long
    Dim sChar           As String
    Dim lEnd            As Long
    Dim bPhrase         As Boolean
    Dim sText           As String
    Dim bPrefix         As Boolean
    Dim sTerm           As String
    Dim lIdx            As Long

    lPos = 1
    Do While lPos <= Len(sQuery)
        sChar = Mid$(sQuery, lPos, 1)
        If pvIsQueryBreak(sChar) Then
            pvRewriteTerms = pvRewriteTerms & sChar
            lPos = lPos + 1
        Else
            bPhrase = (sChar = """")
            If bPhrase Then
                lEnd = InStr(lPos + 1, sQuery, """")
                If lEnd = 0 Then
                    lEnd = Len(sQuery) + 1
                End If
                sText = Mid$(sQuery, lPos + 1, lEnd - lPos - 1)
                lEnd = lEnd + 1
                bPrefix = (Mid$(sQuery, lEnd, 1) = "*")
                If bPrefix Then
                    lEnd = lEnd + 1
                End If
            Else
                lEnd = lPos
                Do While lEnd <= Len(sQuery)
                    If pvIsQueryBreak(Mid$(sQuery, lEnd, 1)) Or Mid$(sQuery, lEnd, 1) = """" Then
                        Exit Do
                    End If
                    lEnd = lEnd + 1
                Loop
                sText = Mid$(sQuery, lPos, lEnd - lPos)
                bPrefix = (Right$(sText, 1) = "*")
                If bPrefix Then
                    sText = Left$(sText, Len(sText) - 1)
                End If
            End If
            If Not bPhrase And (sText = "AND" Or sText = "OR" Or sText = "NOT" Or sText = "NEAR" Or Left$(sText, 5) = "NEAR/" Or InStr(sText, ":") > 0) Then
                pvRewriteTerms = pvRewriteTerms & Mid$(sQuery, lPos, lEnd - lPos)
            ElseIf lCount = 0 Then
                pvRewriteTerms = pvRewriteTerms & """" & Replace(sText, """", """""") & """" & IIf(bPrefix, "*", vbNullString)
            Else
                sTerm = pvJoinPhrase(sText)
                If LenB(sTerm) <> 0 Then
                    sTerm = sTerm & IIf(bPrefix, "*", vbNullString)
                    pvRewriteTerms = pvRewriteTerms & "("
                    For lIdx = 0 To lCount - 1
                        pvRewriteTerms = pvRewriteTerms & IIf(lIdx > 0, " OR ", vbNullString) & aColumns(lIdx) & ":" & sTerm
                    Next
                    pvRewriteTerms = pvRewriteTerms & ")"
                End If
            End If
            lPos = lEnd
        End If
    Loop
End Function

Private Function pvIsQueryBreak(sChar As String) As Boolean
    Select Case sChar
    Case " ", "(", ")"
        pvIsQueryBreak = True
    Case Else
        pvIsQueryBreak = (AscW(sChar) < 32)
    End Select
End Function

'--- FTS4 takes a column filter on a word only, a phrase becomes one word the tokenizer splits back as in aaa.bbb
Private Function pvJoinPhrase(sText As String) As String
    Dim lIdx            As Long
    Dim sChar           As String

    For lIdx = 1 To Len(sText)
        sChar = Mid$(sText, lIdx, 1)
        If InStr(STR_PHRASE_BREAKS, sChar) > 0 Or AscW(sChar) < 32 Then
            sChar = "."
        End If
        pvJoinPhrase = pvJoinPhrase & sChar
    Next
    Do While Left$(pvJoinPhrase, 1) = "."
        pvJoinPhrase = Mid$(pvJoinPhrase, 2)
    Loop
    Do While Right$(pvJoinPhrase, 1) = "."
        pvJoinPhrase = Left$(pvJoinPhrase, Len(pvJoinPhrase) - 1)
    Loop
End Function

Private Function pvIsBareword(sName As String) As Boolean
    Dim lIdx            As Long

    For lIdx = 1 To Len(sName)
        Select Case AscW(Mid$(sName, lIdx, 1))
        Case 48 To 57, 65 To 90, 95, 97 To 122
        Case Else
            Exit Function
        End Select
    Next
    pvIsBareword = (Len(sName) > 0)
End Function

'--- (re)creates a temp index that went away (a rolled back transaction) and refills it after other connections committed
Private Sub pvRefreshIndex(ByVal lIdx As Long)
    Dim vVersion        As Variant

    With m_aIndexes(lIdx)
        If Not .TempUsed Then
            Exit Sub
        End If
        If IsEmpty(SqliteQueryValue(m_hDb, "SELECT 1 FROM temp.sqlite_master WHERE type = 'table' AND name = " & QuoteString(.TempName))) Then
            pvCreateTempIndex lIdx
        ElseIf LenB(.Schema) <> 0 Then
            vVersion = pvGetDataVersion(.Schema)
            If vVersion <> .DataVersion Then
                SqliteExec m_hDb, "DELETE FROM " & .FtsSql(0)
                pvFillTempIndex lIdx
            End If
        End If
    End With
End Sub

Private Sub pvCreateTempIndex(ByVal lIdx As Long)
    Dim sColumns        As String
    Dim sKey            As String
    Dim sInsert         As String
    Dim sDelete         As String

    With m_aIndexes(lIdx)
        sColumns = pvJoinTempColumns(lIdx, vbNullString, ByIndex:=True)
        If .IsFts5(0) Then
            sKey = "rowid"
            SqliteExec m_hDb, "CREATE VIRTUAL TABLE " & .FtsSql(0) & " USING fts5(" & sColumns & ")"
        Else
            sKey = "docid"
            '--- unicode61 folds case beyond ASCII, the default tokenizer when it is not compiled in
            SqliteExecQuiet m_hDb, "CREATE VIRTUAL TABLE " & .FtsSql(0) & " USING fts4(" & sColumns & ", tokenize=unicode61)"
            If IsEmpty(SqliteQueryValue(m_hDb, "SELECT 1 FROM temp.sqlite_master WHERE type = 'table' AND name = " & QuoteString(.TempName))) Then
                SqliteExec m_hDb, "CREATE VIRTUAL TABLE " & .FtsSql(0) & " USING fts4(" & sColumns & ")"
            End If
        End If
        If .Track Then
            sInsert = "INSERT INTO " & QuoteIdentifier(.TempName) & "(" & sKey & ", " & sColumns & ") VALUES (new." & .Rowid & ", " & _
                pvJoinTempColumns(lIdx, "new.", ByIndex:=False) & ");"
            sDelete = "DELETE FROM " & QuoteIdentifier(.TempName) & " WHERE " & sKey & " = old." & .Rowid & ";"
            SqliteExec m_hDb, "CREATE TEMP TRIGGER " & QuoteIdentifier(.TempName & "_i") & " AFTER INSERT ON " & .TableSql & " BEGIN " & sInsert & " END;" & _
                "CREATE TEMP TRIGGER " & QuoteIdentifier(.TempName & "_d") & " AFTER DELETE ON " & .TableSql & " BEGIN " & sDelete & " END;" & _
                "CREATE TEMP TRIGGER " & QuoteIdentifier(.TempName & "_u") & " AFTER UPDATE ON " & .TableSql & " BEGIN " & sDelete & " " & sInsert & " END"
        End If
        '--- goes with an owned table whatever data source on the handle drops it
        SqliteAddTableDrop m_hDb, .TableSql, "DROP TABLE IF EXISTS " & .FtsSql(0)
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
        dblRows = SqliteExec(m_hDb, "INSERT INTO " & .FtsSql(0) & "(" & IIf(.IsFts5(0), "rowid", "docid") & ", " & pvJoinTempColumns(lIdx, vbNullString, ByIndex:=True) & _
            ") SELECT " & .Rowid & ", " & pvJoinTempColumns(lIdx, vbNullString, ByIndex:=False) & " FROM " & .TableSql)
        If TraceEnabled() Then
            TraceLog "    fts" & IIf(.IsFts5(0), "5 ", "4 ") & .FtsSql(0) & " for " & .TableSql & ": " & .SourceColumns(0) & " columns, " & dblRows & " rows, " & _
                Format$(Timer - dblStart, "0.000") & " s"
        End If
    End With
End Sub

'--- the text columns of the temp index joined by commas, ByIndex as named in the index else as in the table with sPrefix
Private Function pvJoinTempColumns(ByVal lIdx As Long, sPrefix As String, ByVal ByIndex As Boolean) As String
    Dim lCol            As Long

    With m_aIndexes(lIdx)
        For lCol = 0 To .ColumnCount - 1
            If .Sources(lCol) >= 0 Then
                pvJoinTempColumns = pvJoinTempColumns & IIf(LenB(pvJoinTempColumns) <> 0, ", ", vbNullString) & _
                    IIf(ByIndex, .MatchNames(lCol, 0), sPrefix & .ColumnSql(lCol))
            End If
        Next
    End With
End Function

Private Function pvGetDataVersion(sSchema As String) As Variant
    pvGetDataVersion = SqliteQueryValue(m_hDb, "PRAGMA " & QuoteIdentifier(sSchema) & ".data_version")
End Function
