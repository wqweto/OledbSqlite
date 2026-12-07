VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cOsqRowset"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=========================================================================
'
' OledbSqlite
' OLE DB rowset: keyset over the rowids of a table (scrollable, bookmarks,
' LRU block cache) or forward-only over a running statement
'
' Keyset: the rowids in an array (8 bytes a row) in table order, or in the
' order of the current index after IRowsetIndex.SetIndex. Rows load in
' blocks of 100 on the first GetData of a data column (ADO makes one
' accessor per column) into an LRU cache of Cursor Cache Rows rows,
' blocks with live HROWs stay. The bookmark is the keyset position.
' Views, WITHOUT ROWID tables and scrolling SELECTs are copied into temp
' as snapshots (rowid 1..N) and read the same way, read-only.
'
' Changes (IRowsetChange/IRowsetUpdate) are pending records by position
' with a mask of changed columns, shown over the table values and written
' as INSERT/UPDATE/DELETE by rowid with RETURNING. New rows go to the end
' of the keyset, deleted ones stay as gaps so bookmarks do not move.
'
' Forward-only: steps the statement, the first row already stepped to type
' the undeclared columns. Static rowsets (columns rowset, schema rowsets)
' hold their rows in memory. Tables without a key column get a hidden
' rowid column for the cursor engine. IColumnsRowset of every rowset but
' the static ones reports the base tables, base columns, keys, defaults
' and uniqueness (these two loaded only when asked for) and, under a GUID
' of the provider, RC6's ColumnType and OriginalDataType, which ADO shows
' in Field.Properties of server-side recordsets. Chapters of IRowsetView
' (cOsqView) are filtered and sorted lists of keyset positions of the
' same rowset.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "cOsqRowset"

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_BLOCK_SIZE            As Long = 100
Private Const LNG_NARROW_COLUMNS        As Long = 10
Private Const LNG_SEEK_STEPS            As Long = 2
Private Const LNG_COLUMN_SCAN_RATIO     As Long = 8
Private Const LNG_COLUMN_CACHE_ROWS     As Long = 1000000
Private Const LNG_BOOKMARK_SIZE         As Long = 4
Private Const DBCOL_PROPID_BOOKMARK     As Long = 2
Private Const DB_INVALIDCOLUMN          As Long = -1
Private Const STR_PRIMARY_KEY_INDEX     As String = "PRIMARY KEY"
Private Const STR_OSQ_COLUMNGUID        As String = "{6C5928DD-228C-4BC0-B15D-643712388E04}"
Private Const LNG_ID_COLUMNTYPE         As Long = -1
Private Const LNG_ID_ORIGINALDATATYPE   As Long = -2

Private Enum UcsOsqRowsetMode
    ucsRsmKeyset
    ucsRsmForward
End Enum

Private Enum UcsOsqFieldType
    ucsFtInteger = 1
    ucsFtDouble
    ucsFtText
    ucsFtBlob
    ucsFtNull
    ucsFtDate
    ucsFtBoolean
    ucsFtShortDate
    ucsFtTime
End Enum

Private Enum UcsOsqRowState
    ucsRwsNotLoaded
    ucsRwsPresent
    ucsRwsDeleted
End Enum

Private Type UcsOsqRow
    RefCount                    As Long
    Position                    As Long
    Status                      As Long
    Values()                    As Variant
    BlockSlot                   As Long
    BlockIndex                  As Long
    NextFree                    As Long
    Chapter                     As Long
    Rank                        As Long
End Type

Private Type UcsOsqBlock
    Number                      As Long
    Stamp                       As Long
    Pins                        As Long
    Values()                    As Variant
    Converted()                 As Long
    State()                     As Byte
    Serials()                   As Long
End Type

Private Type UcsOsqColumnCache
    Count                       As Long
    Values()                    As Variant
End Type

Private Type UcsOsqPending
    Position                    As Long
    Status                      As Long
    Values()                    As Variant
    Changed()                   As Boolean
End Type

Private Type UcsOsqIndexColumn
    Name                        As String
    Collation                   As String
    Descending                  As Boolean
End Type

Private Type UcsOsqChapter
    RefCount                    As Long
    Count                       As Long
    Positions()                 As Long
    Ranks()                     As Long
    FetchRank                   As Long
    Sorted                      As Boolean
    Spec                        As Variant
    Source                      As LongPtr
    Where                       As String
    Params()                    As Variant
    ParamCount                  As Long
End Type

Private m_lHeaderPtr                As LongPtr
Private m_oSession                  As cOsqSession
Private m_oCommand                  As cOsqCommand
Private m_oProps                    As cOsqProperties
Private m_oAccessors                As cOsqAccessors
Private m_eMode                     As UcsOsqRowsetMode
Private m_sTableSql                 As String
Private m_sSchemaName               As String
Private m_sTableName                As String
Private m_aColumns()                As UcsOsqColumn
Private m_lColumnCount              As Long
Private m_aColumnTypes()            As Long
Private m_aRows()                   As UcsOsqRow
Private m_lRowSlots                 As Long
Private m_lFreeRow                  As Long
Private m_lFetchPos                 As Long
Private m_aKeys()                   As Currency
Private m_lKeyCount                 As Long
Private m_hBlockStmt                As LongPtr
Private m_aBlocks()                 As UcsOsqBlock
Private m_lBlockCount               As Long
Private m_lStamp                    As Long
Private m_lNextKey                  As Long

Private m_aColumnSeen()             As Long
Private m_aLoadColumns()            As Long
Private m_lLoadColumnCount          As Long
Private m_lLoadSerial               As Long
Private m_aColumnCache()            As UcsOsqColumnCache
Private m_lCachedColumns            As Long
Private m_lNarrowCost               As Long
Private m_bCacheColumns             As Boolean
Private m_hStmt                     As LongPtr
Private m_bHasRow                   As Boolean
Private m_bEof                      As Boolean
Private m_sRowid                    As String
Private m_bUpdatable                As Boolean
Private m_aDeleted()                As Long
Private m_lDeletedCount             As Long
Private m_bDeferred                 As Boolean
Private m_sSnapshotSql              As String
Private m_sOwnedSql                 As String
Private m_lHiddenCount              As Long
Private m_bStatic                   As Boolean
Private m_bConstraintsLoaded        As Boolean
Private m_eValueFlags               As UcsOsqValueFlags
Private m_aStaticValues()           As Variant
Private m_lStaticCount              As Long
Private m_aPending()                As UcsOsqPending
Private m_lPendingCount             As Long
Private m_bIndexable                As Boolean
Private m_sIndexName                As String
Private m_aIndexColumns()           As UcsOsqIndexColumn
Private m_lIndexColumnCount         As Long
Private m_bPositionalNames          As Boolean
Private m_lKeysVersion              As Long
Private m_lKeyIndexVersion          As Long
Private m_bKeysAscending            As Boolean
Private m_aKeyIndex()               As Long
Private m_aChapters()               As UcsOsqChapter
Private m_lChapterSlots             As Long
Private m_bRc6Compat                As Boolean

'=========================================================================
' Error management
'=========================================================================

Private Function ComError(sFunction As String) As Long
    ComError = PopComError(PushError, STR_MODULE_NAME, sFunction)
End Function

Private Sub RaiseError(sFunction As String)
    PopRaiseError PushError, STR_MODULE_NAME, sFunction
End Sub

'=========================================================================
' Properties
'=========================================================================

Friend Property Get frValueFlags() As UcsOsqValueFlags
    frValueFlags = m_eValueFlags
End Property

Friend Property Get frAccessors() As cOsqAccessors
    Set frAccessors = m_oAccessors
End Property

'=========================================================================
' Methods
'=========================================================================

'--- rowset over a table or view opened by IOpenRowset, keyset when the consumer asks for scrolling
Friend Function frInitTable(oSession As cOsqSession, sTable As String, ByVal lSetCount As Long, ByVal lSetsPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frInitTable"
    Dim hDb             As LongPtr
    Dim sType           As String
    Dim oRequested      As cOsqProperties
    Dim sOwnedSql       As String
    Dim bWantChange     As Boolean
    Dim bSnapshot       As Boolean
    Dim lFailed         As Long
    Dim hResult         As Long

    On Error GoTo EH
    Set m_oSession = oSession
    hDb = m_oSession.frDbHandle
    sType = pvResolveTable(sTable)
    If LenB(sType) = 0 Then
        frInitTable = DB_E_NOTABLE
        Exit Function
    End If
    '--- scrolling and changes need a rowid, views and WITHOUT ROWID tables scroll over a read-only snapshot
    Set oRequested = New cOsqProperties
    InitRowsetProps oRequested
    oRequested.frSetProperties lSetCount, lSetsPtr, ucsPsmRowset Or ucsPsmOsqRowset
    If pvIsDropTable(sType, oRequested) Then
        sOwnedSql = m_sTableSql
    End If
    bWantChange = (oRequested.frValue(ucsPsRowset, DBPROP_IRowsetChange) = True Or oRequested.frValue(ucsPsRowset, DBPROP_UPDATABILITY) <> 0)
    m_eMode = ucsRsmForward
    If sType = "table" And (bWantChange Or pvNeedsScrolling(oRequested)) Then
        m_eMode = ucsRsmKeyset
        m_sRowid = pvGetRowidName(hDb)
        If LenB(m_sRowid) <> 0 Then
            m_bUpdatable = bWantChange
            m_bDeferred = bWantChange And oRequested.frValue(ucsPsRowset, DBPROP_IRowsetUpdate) = True
        Else
            bSnapshot = True
        End If
    ElseIf sType = "view" And pvNeedsScrolling(oRequested) Then
        m_eMode = ucsRsmKeyset
        bSnapshot = True
    End If
    m_bIndexable = (m_eMode = ucsRsmKeyset And Not bSnapshot)
    pvFixProps
    hResult = m_oProps.frSetProperties(lSetCount, lSetsPtr, ucsPsmRowset Or ucsPsmOsqRowset, RequiredFailed:=lFailed)
    If lFailed > 0 Then
        frInitTable = DB_E_ERRORSOCCURRED
        Exit Function
    End If
    If bSnapshot Then
        pvCreateSnapshot hDb
        m_sRowid = pvGetRowidName(hDb)
    End If
    If m_eMode = ucsRsmKeyset Then
        m_hBlockStmt = SqlitePrepare(hDb, "SELECT " & m_sRowid & ", * FROM " & m_sTableSql & " WHERE " & m_sRowid & " BETWEEN ?1 AND ?2")
        pvLoadColumns m_hBlockStmt, 1, SampleTable:=True
        pvLoadKeys hDb
        pvInitBlocks
        m_bCacheColumns = True
    Else
        m_hStmt = SqlitePrepare(hDb, "SELECT * FROM " & m_sTableSql)
        pvLoadColumns m_hStmt, 0, SampleTable:=True
        '--- without a primary key the cursor engine finds rows by a hidden rowid column
        If sType = "table" And Not pvHasKeyColumn() Then
            m_sRowid = pvGetRowidName(hDb)
            If LenB(m_sRowid) <> 0 Then
                SqliteFinalize m_hStmt
                m_hStmt = SqlitePrepare(hDb, "SELECT *, " & m_sRowid & " FROM " & m_sTableSql)
                pvLoadColumns m_hStmt, 0, SampleTable:=True
                m_aColumns(m_lColumnCount - 1).IsKey = True
                m_lHiddenCount = 1
                m_oProps.frFix ucsPsRowset, DBPROP_HIDDENCOLUMNS, m_lHiddenCount
            End If
        End If
        pvStartForward
    End If
    If LenB(sOwnedSql) <> 0 Then
        SqliteAddTableOwner hDb, sOwnedSql, "DROP TABLE IF EXISTS " & sOwnedSql & m_oSession.frDataSource.frFts.frBuildDropSql(m_sSchemaName, m_sTableName)
        m_sOwnedSql = sOwnedSql
    End If
    pvCreateHeader
    frInitTable = hResult
    Exit Function
EH:
    frInitTable = ComError(FUNC_NAME)
End Function

'--- rowset over a statement of a command, takes over hStmt (already stepped once),
'--- scrolling reads a read-only keyset over a temp copy of the results
Friend Sub frInitStatement(oSession As cOsqSession, oCommand As cOsqCommand, ByVal hStmt As LongPtr, ByVal bHasRow As Boolean, oRequested As cOsqProperties)
    Const FUNC_NAME     As String = "frInitStatement"
    Dim hDb             As LongPtr

    On Error GoTo EH
    Set m_oSession = oSession
    Set m_oCommand = oCommand
    hDb = m_oSession.frDbHandle
    m_hStmt = hStmt
    m_bHasRow = bHasRow
    m_bEof = Not bHasRow
    m_eMode = ucsRsmForward
    If pvNeedsScrolling(oRequested) Then
        m_eMode = ucsRsmKeyset
    End If
    pvFixProps
    pvLoadColumns m_hStmt, 0, SampleTable:=False
    If m_eMode = ucsRsmKeyset Then
        pvCopyStatement hDb
        m_bPositionalNames = True
        m_sRowid = "rowid"
        m_hBlockStmt = SqlitePrepare(hDb, "SELECT rowid, * FROM " & m_sTableSql & " WHERE rowid BETWEEN ?1 AND ?2")
        pvLoadKeys hDb
        pvInitBlocks
    ElseIf m_bEof Then
        SqliteReset m_hStmt
    End If
    pvCreateHeader
    Exit Sub
EH:
    RaiseError FUNC_NAME
End Sub

'--- forward-only rowset over values in memory (lRowCount rows of aValues(column, row)), used for the columns rowset
Friend Sub frInitStatic(oSession As cOsqSession, aColumns() As UcsOsqColumn, aValues() As Variant, ByVal lRowCount As Long)
    Dim lIdx            As Long

    Set m_oSession = oSession
    m_eMode = ucsRsmForward
    m_bStatic = True
    m_lColumnCount = UBound(aColumns) + 1
    ReDim m_aColumns(0 To m_lColumnCount) As UcsOsqColumn
    ReDim m_aColumnTypes(0 To m_lColumnCount) As Long
    m_aColumnTypes(0) = DBTYPE_I4
    For lIdx = 0 To m_lColumnCount - 1
        m_aColumns(lIdx) = aColumns(lIdx)
        m_aColumnTypes(lIdx + 1) = aColumns(lIdx).DbType
    Next
    m_aStaticValues = aValues
    m_lStaticCount = lRowCount
    m_bEof = (lRowCount = 0)
    pvFixProps
    pvCreateHeader
End Sub

Friend Function frQueryInterface(ByVal lIidPtr As LongPtr, ByVal lObjectPtr As LongPtr) As Long
    frQueryInterface = ComQueryInterface(m_lHeaderPtr, lIidPtr, lObjectPtr)
End Function

Friend Sub frCopyColumnTypes(aTypes() As Long)
    aTypes = m_aColumnTypes
End Sub

'--- column lOrdinal in SQL on m_sTableSql, a copied statement names its columns by position
Friend Function frGetColumnExpr(ByVal lOrdinal As Long) As String
    If m_bPositionalNames Then
        frGetColumnExpr = "c" & lOrdinal
    Else
        frGetColumnExpr = QuoteIdentifier(m_aColumns(lOrdinal - 1).Name)
    End If
End Function

'--- ordinal of the column named sName, 0 when there is none
Friend Function frFindColumn(sName As String) As Long
    Dim lIdx            As Long

    For lIdx = 0 To m_lColumnCount - m_lHiddenCount - 1
        If StrComp(m_aColumns(lIdx).Name, sName, vbTextCompare) = 0 Then
            frFindColumn = lIdx + 1
            Exit Function
        End If
    Next
End Function

'--- condition on the rows with the words of FTS query sQuery (rewritten for the index, bound to parameter sParam) in any of lCount
'--- columns aOrdinals, through FTS tables of the database for a base table or a temp index (a snapshot does not change)
Friend Function frGetMatchExpr(aOrdinals() As Long, ByVal lCount As Long, sQuery As String, sParam As String) As String
    Dim sSchema         As String
    Dim sTable          As String
    Dim bTrack          As Boolean
    Dim aNames()        As String
    Dim aExprs()        As String
    Dim lIdx            As Long
    Dim aWanted()       As Long

    If LenB(m_sSnapshotSql) = 0 Then
        sSchema = m_sSchemaName
        sTable = m_sTableName
        bTrack = Not m_oSession.frDataSource.frIsReadOnly
    End If
    ReDim aNames(0 To m_lColumnCount) As String
    ReDim aExprs(0 To m_lColumnCount) As String
    For lIdx = 0 To m_lColumnCount - 1
        If frIsFullTextColumn(lIdx + 1) Then
            aNames(lIdx) = m_aColumns(lIdx).Name
            aExprs(lIdx) = frGetColumnExpr(lIdx + 1)
        End If
    Next
    ReDim aWanted(0 To lCount) As Long
    For lIdx = 0 To lCount - 1
        aWanted(lIdx) = aOrdinals(lIdx) - 1
    Next
    frGetMatchExpr = m_oSession.frDataSource.frFts.frGetMatchExpr(sSchema, sTable, m_sTableSql, m_sRowid, aNames, aExprs, m_lColumnCount, aWanted, lCount, _
        bTrack, sQuery, sParam)
End Function

'--- column lOrdinal is a text column with words for full-text search (GUID columns are DBTYPE_GUID)
Friend Function frIsFullTextColumn(ByVal lOrdinal As Long) As Boolean
    If lOrdinal >= 1 And lOrdinal <= m_lColumnCount Then
        Select Case m_aColumnTypes(lOrdinal)
        Case DBTYPE_WSTR, DBTYPE_STR, DBTYPE_BSTR
            frIsFullTextColumn = True
        End Select
    End If
End Function

'--- recreates or refills the temp full-text index of the table gone away or stale since a filter was set
Friend Sub frRefreshFts()
    m_oSession.frDataSource.frFts.frRefreshIndex m_sTableSql
End Sub

'--- chapter of the rows matching sWhere (all rows when empty) in the order of sOrderBy, keyset order when empty,
'--- limited to the rows of chapter hSource and in its order when there is no sOrderBy
Friend Function frOpenChapter(sWhere As String, aParams() As Variant, ByVal lParamCount As Long, sOrderBy As String, ByVal hSource As LongPtr, vSpec As Variant, ByVal lChapterPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frOpenChapter"
    Dim lSource         As Long
    Dim sSql            As String
    Dim hDb             As LongPtr
    Dim hStmt           As LongPtr
    Dim lIdx            As Long
    Dim lResult         As Long
    Dim aMarks()        As Long
    Dim aOrder()        As Long
    Dim lCount          As Long
    Dim lPos            As Long
    Dim lKept           As Long
    Dim lChap           As Long

    On Error GoTo EH
    If lChapterPtr = NULL_PTR Then
        frOpenChapter = E_INVALIDARG
        Exit Function
    End If
    Call PokePtr(lChapterPtr, NULL_PTR)
    frOpenChapter = pvGetChapterIndex(hSource, lSource)
    If frOpenChapter < 0 Then
        Exit Function
    End If
    sSql = "SELECT " & m_sRowid & " FROM " & m_sTableSql
    If LenB(sWhere) <> 0 Then
        sSql = sSql & " WHERE " & sWhere
    End If
    If LenB(sOrderBy) <> 0 Then
        sSql = sSql & " ORDER BY " & sOrderBy & ", " & m_sRowid
    End If
    If TraceEnabled() Then
        TraceLog "    chapter " & sSql
    End If
    hDb = m_oSession.frDbHandle
    hStmt = SqlitePrepare(hDb, sSql)
    For lIdx = 0 To lParamCount - 1
        lResult = SqliteBindVariant(hStmt, lIdx + 1, aParams(lIdx))
        If lResult <> SQLITE_OK Then
            SqliteFinalize hStmt
            On Error GoTo 0
            Err.Raise SqliteGetHResult(lResult), , SqliteGetError(hDb, lResult)
        End If
    Next
    '--- matching rows in query order, aMarks flags their keyset positions
    ReDim aMarks(0 To m_lKeyCount) As Long
    ReDim aOrder(0 To 1023) As Long
    Do While SqliteStep(hDb, hStmt)
        lPos = pvFindKeyPos(stub_sqlite3_column_int64(hStmt, 0))
        If lPos > 0 Then
            If aMarks(lPos) = 0 And Not pvIsDeletedPos(lPos) Then
                lCount = lCount + 1
                If lCount > UBound(aOrder) Then
                    ReDim Preserve aOrder(0 To 2 * lCount) As Long
                End If
                aOrder(lCount) = lPos
                aMarks(lPos) = lCount
            End If
        End If
    Loop
    SqliteFinalize hStmt
    '--- unsorted rows keep the order of the source chapter or of the keyset
    If LenB(sOrderBy) = 0 And lSource >= 0 Then
        For lIdx = 1 To m_aChapters(lSource).Count
            lPos = m_aChapters(lSource).Positions(lIdx)
            If aMarks(lPos) <> 0 Then
                lKept = lKept + 1
                aOrder(lKept) = lPos
            End If
        Next
    ElseIf LenB(sOrderBy) = 0 Then
        For lPos = 1 To m_lKeyCount
            If aMarks(lPos) <> 0 Then
                lKept = lKept + 1
                aOrder(lKept) = lPos
            End If
        Next
    ElseIf lSource >= 0 Then
        For lIdx = 1 To lCount
            If pvGetChapterRank(lSource, aOrder(lIdx)) > 0 Then
                lKept = lKept + 1
                aOrder(lKept) = aOrder(lIdx)
            End If
        Next
    Else
        lKept = lCount
    End If
    lChap = pvAllocChapter()
    With m_aChapters(lChap)
        ReDim .Ranks(0 To m_lKeyCount) As Long
        For lIdx = 1 To lKept
            .Ranks(aOrder(lIdx)) = lIdx
        Next
        ReDim Preserve aOrder(0 To lKept) As Long
        .Positions = aOrder
        .Count = lKept
        .FetchRank = 0
        .Sorted = (LenB(sOrderBy) <> 0)
        If lSource >= 0 Then
            .Sorted = .Sorted Or m_aChapters(lSource).Sorted
        End If
        .Spec = vSpec
        .Source = hSource
        .Where = sWhere
        .Params = aParams
        .ParamCount = lParamCount
        If TraceEnabled() Then
            TraceLog "    chapter " & lChap + 1 & ": " & .Count & " rows"
        End If
    End With
    Call PokePtr(lChapterPtr, lChap + 1)
    Exit Function
EH:
    SqliteFinalize hStmt
    frOpenChapter = ComError(FUNC_NAME)
End Function

'--- IRowset

Friend Function frAddRefRows(ByVal lCount As LongPtr, ByVal lRowsPtr As LongPtr, ByVal lRefCountsPtr As LongPtr, ByVal lStatusPtr As LongPtr) As Long
    Dim lIdx            As Long
    Dim hRow            As LongPtr
    Dim lGood           As Long
    Dim lBad            As Long

    If lCount = 0 Then
        Exit Function
    End If
    If lRowsPtr = NULL_PTR Then
        frAddRefRows = E_INVALIDARG
        Exit Function
    End If
    For lIdx = 0 To lCount - 1
        hRow = PeekPtr(lRowsPtr + lIdx * PTR_SIZE)
        If pvIsValidRow(hRow) Then
            With m_aRows(hRow - 1)
                .RefCount = .RefCount + 1
                pvSetRowResult lRefCountsPtr, lStatusPtr, lIdx, .RefCount, DBROWSTATUS_S_OK
            End With
            lGood = lGood + 1
        Else
            pvSetRowResult lRefCountsPtr, lStatusPtr, lIdx, 0, DBROWSTATUS_E_INVALID
            lBad = lBad + 1
        End If
    Next
    frAddRefRows = pvGetResult(lGood, lBad)
End Function

'--- also IRowsetUpdate.GetOriginalData when Original is set, i.e. without the pending changes
Friend Function frGetData(ByVal hRow As LongPtr, ByVal hAccessor As LongPtr, ByVal lDataPtr As LongPtr, Optional ByVal Original As Boolean) As Long
    Const FUNC_NAME     As String = "frGetData"
    Dim lPend           As Long
    Dim bNew            As Boolean
    Dim bLoaded         As Boolean
    Dim vNull           As Variant
    Dim lIdx            As Long
    Dim uBinding        As DBBINDING
    Dim lStatus         As Long
    Dim lCol            As Long
    Dim bCached         As Boolean
    Dim lSerial         As Long
    Dim lGood           As Long
    Dim lBad            As Long

    On Error GoTo EH
    If Not pvIsValidRow(hRow) Then
        frGetData = DB_E_BADROWHANDLE
        Exit Function
    End If
    frGetData = pvCheckAccessor(hAccessor, lDataPtr)
    If frGetData < 0 Then
        Exit Function
    End If
    lPend = pvFindPending(m_aRows(hRow - 1).Position)
    If lPend >= 0 Then
        bNew = (m_aPending(lPend).Status = DBPENDINGSTATUS_NEW)
        If m_aPending(lPend).Status = DBPENDINGSTATUS_DELETED And Not Original Then
            frGetData = DB_E_DELETEDROW
            Exit Function
        End If
        If Original Then
            lPend = -1
        End If
    End If
    '--- keyset values are read on the first column binding, bookmark-only accessors never touch the table
    bLoaded = (m_eMode <> ucsRsmKeyset)
    vNull = Null
    With m_aRows(hRow - 1)
        For lIdx = 0 To m_oAccessors.frBindingCount(hAccessor) - 1
            m_oAccessors.frGetBinding hAccessor, lIdx, uBinding
            If uBinding.iOrdinal = 0 Then
                lStatus = SetBindingValue(uBinding, lDataPtr, CLng(.Position))
            ElseIf pvHasPendingValue(lPend, uBinding.iOrdinal) Then
                lStatus = SetBindingValue(uBinding, lDataPtr, m_aPending(lPend).Values(uBinding.iOrdinal - 1))
            ElseIf bNew Then
                lStatus = SetBindingValue(uBinding, lDataPtr, vNull)
            Else
                lCol = uBinding.iOrdinal - 1
                bCached = False
                '--- a whole column cached by keyset position needs no row loaded
                If m_lCachedColumns > 0 Then
                    If .Position > 0 And .Position <= m_aColumnCache(lCol).Count Then
                        bCached = Not IsEmpty(m_aColumnCache(lCol).Values(.Position - 1))
                    End If
                End If
                If bCached Then
                    lStatus = SetBindingValue(uBinding, lDataPtr, m_aColumnCache(lCol).Values(.Position - 1))
                Else
                    If Not bLoaded Then
                        If Not pvLoadKeysetRow(hRow, Accessor:=hAccessor) Then
                            frGetData = DB_E_DELETEDROW
                            Exit Function
                        End If
                        bLoaded = True
                    End If
                    If .BlockSlot >= 0 Then
                        m_aColumnSeen(lCol) = m_lLoadSerial
                        lSerial = m_aBlocks(.BlockSlot).Serials(.BlockIndex)
                        '--- a row loaded with some columns only lacks those not asked for lately
                        If lSerial > 0 Then
                            If m_aBlocks(.BlockSlot).Converted(lCol, .BlockIndex) <> lSerial Then
                                If Not pvReloadKeysetRow(hRow, hAccessor) Then
                                    frGetData = DB_E_DELETEDROW
                                    Exit Function
                                End If
                            End If
                        End If
                        lStatus = SetBindingValue(uBinding, lDataPtr, m_aBlocks(.BlockSlot).Values(lCol, .BlockIndex))
                    Else
                        lStatus = SetBindingValue(uBinding, lDataPtr, .Values(lCol))
                    End If
                End If
            End If
            Select Case lStatus
            Case DBSTATUS_S_OK, DBSTATUS_S_ISNULL, DBSTATUS_S_TRUNCATED
                lGood = lGood + 1
            Case Else
                lBad = lBad + 1
            End Select
        Next
    End With
    frGetData = pvGetResult(lGood, lBad)
    Exit Function
EH:
    frGetData = ComError(FUNC_NAME)
End Function

Friend Function frGetNextRows(ByVal hChapter As LongPtr, ByVal lOffset As LongPtr, ByVal lCount As LongPtr, ByVal lObtainedPtr As LongPtr, ByVal lRowsPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetNextRows"
    Dim lChap           As Long
    Dim lRank           As Long
    Dim lObtained       As Long
    Dim hRow            As LongPtr

    On Error GoTo EH
    If lObtainedPtr = NULL_PTR Or lRowsPtr = NULL_PTR Then
        frGetNextRows = E_INVALIDARG
        Exit Function
    End If
    Call PokePtr(lObtainedPtr, NULL_PTR)
    If m_eMode = ucsRsmForward Then
        frGetNextRows = pvFetchForward(lOffset, lCount, lObtainedPtr, lRowsPtr)
        Exit Function
    End If
    frGetNextRows = pvGetChapterIndex(hChapter, lChap)
    If frGetNextRows < 0 Or lCount = 0 Then
        Exit Function
    End If
    '--- the fetch position is kept after a keyset position, so own deletes do not move it
    If lChap >= 0 Then
        lRank = m_aChapters(lChap).FetchRank + lOffset
    Else
        lRank = m_lFetchPos - pvCountDeletedBefore(m_lFetchPos + 1) + lOffset
    End If
    If lRank < 0 Then
        frGetNextRows = DB_E_BADSTARTPOSITION
        Exit Function
    End If
    If lCount > 0 Then
        frGetNextRows = pvFetchKeyset(lChap, lRank + 1, lCount, lObtainedPtr, lRowsPtr)
    Else
        frGetNextRows = pvFetchKeyset(lChap, lRank, lCount, lObtainedPtr, lRowsPtr)
    End If
    lObtained = PeekPtr(lObtainedPtr)
    If lChap >= 0 Then
        If lObtained = 0 Then
            m_aChapters(lChap).FetchRank = IIf(lCount > 0, m_aChapters(lChap).Count, 0)
        ElseIf lCount > 0 Then
            m_aChapters(lChap).FetchRank = lRank + lObtained
        Else
            m_aChapters(lChap).FetchRank = lRank - lObtained
        End If
    ElseIf lObtained > 0 Then
        hRow = PeekPtr(PeekPtr(lRowsPtr) + (lObtained - 1) * PTR_SIZE)
        m_lFetchPos = m_aRows(hRow - 1).Position + IIf(lCount > 0, 0, -1)
    ElseIf lCount > 0 Then
        m_lFetchPos = m_lKeyCount
    Else
        m_lFetchPos = 0
    End If
    Exit Function
EH:
    frGetNextRows = ComError(FUNC_NAME)
End Function

Friend Function frReleaseRows(ByVal lCount As LongPtr, ByVal lRowsPtr As LongPtr, ByVal lOptionsPtr As LongPtr, ByVal lRefCountsPtr As LongPtr, ByVal lStatusPtr As LongPtr) As Long
    Dim lIdx            As Long
    Dim hRow            As LongPtr
    Dim lGood           As Long
    Dim lBad            As Long

    If lCount = 0 Then
        Exit Function
    End If
    If lRowsPtr = NULL_PTR Then
        frReleaseRows = E_INVALIDARG
        Exit Function
    End If
    For lIdx = 0 To lCount - 1
        hRow = PeekPtr(lRowsPtr + lIdx * PTR_SIZE)
        If pvIsValidRow(hRow) Then
            With m_aRows(hRow - 1)
                .RefCount = .RefCount - 1
                pvSetRowResult lRefCountsPtr, lStatusPtr, lIdx, .RefCount, DBROWSTATUS_S_OK
            End With
            If m_aRows(hRow - 1).RefCount = 0 Then
                pvFreeRow hRow
            End If
            lGood = lGood + 1
        Else
            pvSetRowResult lRefCountsPtr, lStatusPtr, lIdx, 0, DBROWSTATUS_E_INVALID
            lBad = lBad + 1
        End If
    Next
    frReleaseRows = pvGetResult(lGood, lBad)
End Function

Friend Function frRestartPosition(ByVal hChapter As LongPtr) As Long
    Const FUNC_NAME     As String = "frRestartPosition"
    Dim lChap           As Long

    On Error GoTo EH
    If m_eMode = ucsRsmKeyset Then
        frRestartPosition = pvGetChapterIndex(hChapter, lChap)
        If frRestartPosition < 0 Then
            Exit Function
        End If
        If lChap >= 0 Then
            m_aChapters(lChap).FetchRank = 0
            Exit Function
        End If
    End If
    If m_eMode = ucsRsmForward And Not m_bStatic Then
        If m_lFetchPos = 0 And Not m_bEof Then
            Exit Function
        End If
        SqliteReset m_hStmt
        pvStartForward
        frRestartPosition = DB_S_COMMANDREEXECUTED
    End If
    m_lFetchPos = 0
    Exit Function
EH:
    frRestartPosition = ComError(FUNC_NAME)
End Function

'--- IRowsetLocate

'--- rows of a chapter compare by their rank in it
Friend Function frCompare(ByVal hChapter As LongPtr, ByVal lSize1 As LongPtr, ByVal lBookmark1Ptr As LongPtr, ByVal lSize2 As LongPtr, ByVal lBookmark2Ptr As LongPtr, ByVal lComparisonPtr As LongPtr) As Long
    Dim lChap           As Long
    Dim lPos1           As Long
    Dim lPos2           As Long
    Dim lRank1          As Long
    Dim lRank2          As Long
    Dim lResult         As Long

    If lComparisonPtr = NULL_PTR Then
        frCompare = E_INVALIDARG
        Exit Function
    End If
    frCompare = pvGetChapterIndex(hChapter, lChap)
    If frCompare < 0 Then
        Exit Function
    End If
    frCompare = pvGetBookmarkPos(lSize1, lBookmark1Ptr, lPos1)
    If frCompare < 0 Then
        Exit Function
    End If
    frCompare = pvGetBookmarkPos(lSize2, lBookmark2Ptr, lPos2)
    If frCompare < 0 Then
        Exit Function
    End If
    If lChap >= 0 Then
        lRank1 = pvGetChapterRank(lChap, lPos1)
        lRank2 = pvGetChapterRank(lChap, lPos2)
        If lRank1 > 0 And lRank2 > 0 Then
            lPos1 = lRank1
            lPos2 = lRank2
        End If
    End If
    '--- DBBMK_FIRST/DBBMK_LAST compare only for equality
    If lSize1 = 1 Or lSize2 = 1 Then
        If lSize1 = lSize2 And PeekByte(lBookmark1Ptr) = PeekByte(lBookmark2Ptr) Then
            lResult = DBCOMPARE_EQ
        Else
            lResult = DBCOMPARE_NE
        End If
    ElseIf lPos1 < lPos2 Then
        lResult = DBCOMPARE_LT
    ElseIf lPos1 > lPos2 Then
        lResult = DBCOMPARE_GT
    Else
        lResult = DBCOMPARE_EQ
    End If
    Call PokeLong(lComparisonPtr, lResult)
End Function

Friend Function frGetRowsAt(ByVal hReserved As LongPtr, ByVal hChapter As LongPtr, ByVal lSize As LongPtr, ByVal lBookmarkPtr As LongPtr, ByVal lOffset As LongPtr, ByVal lCount As LongPtr, ByVal lObtainedPtr As LongPtr, ByVal lRowsPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetRowsAt"
    Dim lChap           As Long
    Dim lRank           As Long

    On Error GoTo EH
    If lObtainedPtr = NULL_PTR Or lRowsPtr = NULL_PTR Then
        frGetRowsAt = E_INVALIDARG
        Exit Function
    End If
    Call PokePtr(lObtainedPtr, NULL_PTR)
    frGetRowsAt = pvGetChapterIndex(hChapter, lChap)
    If frGetRowsAt < 0 Then
        Exit Function
    End If
    frGetRowsAt = pvGetBookmarkRank(lChap, lSize, lBookmarkPtr, lOffset, lRank)
    If frGetRowsAt < 0 Or lCount = 0 Then
        Exit Function
    End If
    frGetRowsAt = pvFetchKeyset(lChap, lRank, lCount, lObtainedPtr, lRowsPtr)
    Exit Function
EH:
    frGetRowsAt = ComError(FUNC_NAME)
End Function

Friend Function frGetRowsByBookmark(ByVal hChapter As LongPtr, ByVal lCount As LongPtr, ByVal lSizesPtr As LongPtr, ByVal lBookmarksPtr As LongPtr, ByVal lRowsPtr As LongPtr, ByVal lStatusPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetRowsByBookmark"
    Dim lChap           As Long
    Dim lIdx            As Long
    Dim lSize           As LongPtr
    Dim lPos            As Long
    Dim hRow            As LongPtr
    Dim lStatus         As Long
    Dim lGood           As Long
    Dim lBad            As Long

    On Error GoTo EH
    '--- bookmarks are keyset positions, valid in every chapter
    frGetRowsByBookmark = pvGetChapterIndex(hChapter, lChap)
    If frGetRowsByBookmark < 0 Or lCount = 0 Then
        Exit Function
    End If
    If lSizesPtr = NULL_PTR Or lBookmarksPtr = NULL_PTR Or lRowsPtr = NULL_PTR Then
        frGetRowsByBookmark = E_INVALIDARG
        Exit Function
    End If
    For lIdx = 0 To lCount - 1
        hRow = 0
        lSize = PeekPtr(lSizesPtr + lIdx * PTR_SIZE)
        lStatus = DBROWSTATUS_E_INVALID
        If lSize = LNG_BOOKMARK_SIZE Then
            If pvGetBookmarkPos(lSize, PeekPtr(lBookmarksPtr + lIdx * PTR_SIZE), lPos) <> S_OK Then
                lStatus = DBROWSTATUS_E_INVALID
            ElseIf pvIsDeletedPos(lPos) Then
                lStatus = DBROWSTATUS_E_DELETED
            Else
                hRow = pvGetKeysetRow(lPos)
                lStatus = DBROWSTATUS_S_OK
            End If
        End If
        Call PokePtr(lRowsPtr + lIdx * PTR_SIZE, hRow)
        If lStatusPtr <> NULL_PTR Then
            Call PokeLong(lStatusPtr + lIdx * 4, lStatus)
        End If
        If lStatus = DBROWSTATUS_S_OK Then
            lGood = lGood + 1
        Else
            lBad = lBad + 1
        End If
    Next
    frGetRowsByBookmark = pvGetResult(lGood, lBad)
    Exit Function
EH:
    frGetRowsByBookmark = ComError(FUNC_NAME)
End Function

Friend Function frHash(ByVal hChapter As LongPtr, ByVal lCount As LongPtr, ByVal lSizesPtr As LongPtr, ByVal lBookmarksPtr As LongPtr, ByVal lHashesPtr As LongPtr, ByVal lStatusPtr As LongPtr) As Long
    Dim lChap           As Long
    Dim lIdx            As Long
    Dim lSize           As LongPtr
    Dim lPos            As Long
    Dim lStatus         As Long
    Dim lGood           As Long
    Dim lBad            As Long

    frHash = pvGetChapterIndex(hChapter, lChap)
    If frHash < 0 Or lCount = 0 Then
        Exit Function
    End If
    If lSizesPtr = NULL_PTR Or lBookmarksPtr = NULL_PTR Or lHashesPtr = NULL_PTR Then
        frHash = E_INVALIDARG
        Exit Function
    End If
    For lIdx = 0 To lCount - 1
        lSize = PeekPtr(lSizesPtr + lIdx * PTR_SIZE)
        lPos = 0
        lStatus = DBROWSTATUS_E_INVALID
        If lSize = LNG_BOOKMARK_SIZE Then
            If pvGetBookmarkPos(lSize, PeekPtr(lBookmarksPtr + lIdx * PTR_SIZE), lPos) = S_OK Then
                lStatus = DBROWSTATUS_S_OK
            End If
        End If
        Call PokePtr(lHashesPtr + lIdx * PTR_SIZE, lPos)
        If lStatusPtr <> NULL_PTR Then
            Call PokeLong(lStatusPtr + lIdx * 4, lStatus)
        End If
        If lStatus = DBROWSTATUS_S_OK Then
            lGood = lGood + 1
        Else
            lBad = lBad + 1
        End If
    Next
    frHash = pvGetResult(lGood, lBad)
End Function

'--- IRowsetScroll

Friend Function frGetApproximatePosition(ByVal hChapter As LongPtr, ByVal lSize As LongPtr, ByVal lBookmarkPtr As LongPtr, ByVal lPositionPtr As LongPtr, ByVal lRowsPtr As LongPtr) As Long
    Dim lChap           As Long
    Dim lRank           As Long

    frGetApproximatePosition = pvGetChapterIndex(hChapter, lChap)
    If frGetApproximatePosition < 0 Then
        Exit Function
    End If
    If lSize <> 0 Then
        frGetApproximatePosition = pvGetBookmarkRank(lChap, lSize, lBookmarkPtr, 0, lRank)
        If frGetApproximatePosition < 0 Then
            Exit Function
        End If
        If lRank > pvGetRowCount(lChap) Then
            lRank = pvGetRowCount(lChap)
        End If
        If lPositionPtr <> NULL_PTR Then
            Call PokePtr(lPositionPtr, lRank)
        End If
    End If
    If lRowsPtr <> NULL_PTR Then
        Call PokePtr(lRowsPtr, pvGetRowCount(lChap))
    End If
End Function

Friend Function frGetRowsAtRatio(ByVal hReserved As LongPtr, ByVal hChapter As LongPtr, ByVal lNumerator As LongPtr, ByVal lDenominator As LongPtr, ByVal lCount As LongPtr, ByVal lObtainedPtr As LongPtr, ByVal lRowsPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetRowsAtRatio"
    Dim lChap           As Long
    Dim lRank           As Long

    On Error GoTo EH
    If lObtainedPtr = NULL_PTR Or lRowsPtr = NULL_PTR Then
        frGetRowsAtRatio = E_INVALIDARG
        Exit Function
    End If
    Call PokePtr(lObtainedPtr, NULL_PTR)
    frGetRowsAtRatio = pvGetChapterIndex(hChapter, lChap)
    If frGetRowsAtRatio < 0 Then
        Exit Function
    End If
    If lDenominator = 0 Or lNumerator < 0 Or lNumerator > lDenominator Then
        frGetRowsAtRatio = DB_E_BADRATIO
        Exit Function
    End If
    If lCount = 0 Then
        Exit Function
    End If
    lRank = Int(CDbl(lNumerator) * pvGetRowCount(lChap) / lDenominator)
    If lCount > 0 Then
        lRank = lRank + 1
    End If
    frGetRowsAtRatio = pvFetchKeyset(lChap, lRank, lCount, lObtainedPtr, lRowsPtr)
    Exit Function
EH:
    frGetRowsAtRatio = ComError(FUNC_NAME)
End Function

'--- IRowsetFind

'--- rows from the first one matching the criteria value of the single binding of hAccessor, the condition is the one of a
'--- filter, a keyset in rowid order seeks it in SQL from the start row, else the sorted rowids of all matches are looked up by rank
Friend Function frFindNextRow(ByVal hChapter As LongPtr, ByVal hAccessor As LongPtr, ByVal lValuePtr As LongPtr, ByVal lOp As Long, ByVal lSize As LongPtr, _
            ByVal lBookmarkPtr As LongPtr, ByVal lOffset As LongPtr, ByVal lCount As LongPtr, ByVal lObtainedPtr As LongPtr, ByVal lRowsPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frFindNextRow"
    Dim lChap           As Long
    Dim uBinding        As DBBINDING
    Dim vValue          As Variant
    Dim aParams()       As Variant
    Dim oView           As cOsqView
    Dim lParamCount     As Long
    Dim sExpr           As String
    Dim lStep           As Long
    Dim lRank           As Long
    Dim lFound          As Long

    On Error GoTo EH
    If lObtainedPtr = NULL_PTR Or lRowsPtr = NULL_PTR Or lValuePtr = NULL_PTR Then
        frFindNextRow = E_INVALIDARG
        Exit Function
    End If
    Call PokePtr(lObtainedPtr, NULL_PTR)
    frFindNextRow = pvGetChapterIndex(hChapter, lChap)
    If frFindNextRow < 0 Then
        Exit Function
    End If
    If Not m_oAccessors.frIsValid(hAccessor) Then
        frFindNextRow = DB_E_BADACCESSORHANDLE
        Exit Function
    End If
    If (m_oAccessors.frFlags(hAccessor) And DBACCESSOR_ROWDATA) = 0 Then
        frFindNextRow = DB_E_BADACCESSORTYPE
        Exit Function
    End If
    If m_oAccessors.frBindingCount(hAccessor) <> 1 Then
        frFindNextRow = DB_E_BADBINDINFO
        Exit Function
    End If
    m_oAccessors.frGetBinding hAccessor, 0, uBinding
    If GetBindingValue(uBinding, lValuePtr, vValue) <> DBSTATUS_S_OK Then
        frFindNextRow = DB_E_BADBINDINFO
        Exit Function
    End If
    ReDim aParams(0 To 7) As Variant
    Set oView = New cOsqView
    frFindNextRow = oView.frBuildFindCondition(Me, uBinding.iOrdinal, lOp, vValue, aParams, lParamCount, sExpr)
    Set oView = Nothing
    If frFindNextRow < 0 Then
        Exit Function
    End If
    If LenB(sExpr) = 0 Then
        sExpr = "1"
    End If
    lStep = IIf(lCount < 0, -1, 1)
    If lSize = 0 Then
        '--- without a bookmark the search starts at the next fetch position as GetNextRows does
        If lChap >= 0 Then
            lRank = m_aChapters(lChap).FetchRank + lOffset
        Else
            lRank = m_lFetchPos - pvCountDeletedBefore(m_lFetchPos + 1) + lOffset
        End If
        If lStep > 0 Then
            lRank = lRank + 1
        End If
    Else
        frFindNextRow = pvGetBookmarkRank(lChap, lSize, lBookmarkPtr, lOffset, lRank)
        If frFindNextRow < 0 Then
            Exit Function
        End If
    End If
    If lCount = 0 Then
        Exit Function
    End If
    lFound = pvFindRank(lChap, lRank, lStep, sExpr, aParams, lParamCount)
    If lFound = 0 Then
        frFindNextRow = DB_S_ENDOFROWSET
    Else
        frFindNextRow = pvFetchKeyset(lChap, lFound, lCount, lObtainedPtr, lRowsPtr)
    End If
    pvSetFetchRank lChap, lFound, lCount, PeekPtr(lObtainedPtr), lRowsPtr
    Exit Function
EH:
    frFindNextRow = ComError(FUNC_NAME)
End Function

'--- IRowsetView

Friend Function frCreateView(ByVal lUnkOuterPtr As LongPtr, ByVal lIidPtr As LongPtr, ByVal lViewPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frCreateView"
    Dim oView           As cOsqView

    On Error GoTo EH
    If lViewPtr = NULL_PTR Then
        frCreateView = E_INVALIDARG
        Exit Function
    End If
    Call PokePtr(lViewPtr, NULL_PTR)
    If lUnkOuterPtr <> 0 Then
        frCreateView = DB_E_NOAGGREGATION
        Exit Function
    End If
    Set oView = New cOsqView
    frCreateView = oView.frInit(Me, lIidPtr, lViewPtr)
    Exit Function
EH:
    frCreateView = ComError(FUNC_NAME)
End Function

'--- a new view with the filter and sort that opened the chapter
Friend Function frGetView(ByVal hChapter As LongPtr, ByVal lIidPtr As LongPtr, ByVal lSourcePtr As LongPtr, ByVal lViewPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetView"
    Dim lChap           As Long
    Dim oView           As cOsqView

    On Error GoTo EH
    If lSourcePtr = NULL_PTR Or lViewPtr = NULL_PTR Then
        frGetView = E_INVALIDARG
        Exit Function
    End If
    Call PokePtr(lSourcePtr, NULL_PTR)
    Call PokePtr(lViewPtr, NULL_PTR)
    frGetView = pvGetChapterIndex(hChapter, lChap)
    If frGetView < 0 Then
        Exit Function
    End If
    If lChap < 0 Then
        frGetView = DB_E_NOTFOUND
        Exit Function
    End If
    Set oView = New cOsqView
    oView.frSetSpec m_aChapters(lChap).Spec
    frGetView = oView.frInit(Me, lIidPtr, lViewPtr)
    If frGetView >= 0 Then
        Call PokePtr(lSourcePtr, m_aChapters(lChap).Source)
    End If
    Exit Function
EH:
    frGetView = ComError(FUNC_NAME)
End Function

'--- IChapteredRowset

Friend Function frAddRefChapter(ByVal hChapter As LongPtr, ByVal lRefCountPtr As LongPtr) As Long
    Dim lChap           As Long

    frAddRefChapter = pvGetChapterIndex(hChapter, lChap)
    If frAddRefChapter < 0 Then
        Exit Function
    End If
    If lChap < 0 Then
        frAddRefChapter = DB_E_BADCHAPTER
        Exit Function
    End If
    With m_aChapters(lChap)
        .RefCount = .RefCount + 1
        If lRefCountPtr <> NULL_PTR Then
            Call PokeLong(lRefCountPtr, .RefCount)
        End If
    End With
End Function

Friend Function frReleaseChapter(ByVal hChapter As LongPtr, ByVal lRefCountPtr As LongPtr) As Long
    Dim lChap           As Long

    frReleaseChapter = pvGetChapterIndex(hChapter, lChap)
    If frReleaseChapter < 0 Then
        Exit Function
    End If
    If lChap < 0 Then
        frReleaseChapter = DB_E_BADCHAPTER
        Exit Function
    End If
    With m_aChapters(lChap)
        .RefCount = .RefCount - 1
        If lRefCountPtr <> NULL_PTR Then
            Call PokeLong(lRefCountPtr, .RefCount)
        End If
        If .RefCount = 0 Then
            Erase .Positions
            Erase .Ranks
            Erase .Params
            .Spec = Empty
            .Count = 0
            .Source = 0
            .Where = vbNullString
            .ParamCount = 0
        End If
    End With
End Function

'--- IAccessor

Friend Function frCreateAccessor(ByVal lFlags As Long, ByVal lBindCount As LongPtr, ByVal lBindingsPtr As LongPtr, ByVal lRowSize As LongPtr, ByVal lAccessorPtr As LongPtr, ByVal lStatusPtr As LongPtr) As Long
    frCreateAccessor = m_oAccessors.frCreateAccessor(lFlags, lBindCount, lBindingsPtr, lRowSize, lAccessorPtr, lStatusPtr, m_aColumnTypes, m_eMode = ucsRsmKeyset, False)
End Function

'--- IColumnsInfo

Friend Function frGetColumnInfo(ByVal lCountPtr As LongPtr, ByVal lInfoPtr As LongPtr, ByVal lStringsBufferPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetColumnInfo"
    Dim lFirst          As Long
    Dim lCount          As Long
    Dim sBuffer         As String
    Dim aOffset()       As Long
    Dim lIdx            As Long
    Dim lBufferPtr      As LongPtr
    Dim uInfo           As DBCOLUMNINFO
    Dim lInfoSize       As Long
    Dim lOutPtr         As LongPtr

    On Error GoTo EH
    If lCountPtr = NULL_PTR Or lInfoPtr = NULL_PTR Or lStringsBufferPtr = NULL_PTR Then
        frGetColumnInfo = E_INVALIDARG
        Exit Function
    End If
    Call PokePtr(lCountPtr, NULL_PTR)
    Call PokePtr(lInfoPtr, NULL_PTR)
    Call PokePtr(lStringsBufferPtr, NULL_PTR)
    If m_eMode = ucsRsmForward Then
        lFirst = 1
    End If
    lCount = m_lColumnCount + 1 - lFirst
    ReDim aOffset(0 To m_lColumnCount) As Long
    For lIdx = 1 To m_lColumnCount
        aOffset(lIdx) = Len(sBuffer)
        sBuffer = sBuffer & m_aColumns(lIdx - 1).Name & vbNullChar
    Next
    If LenB(sBuffer) <> 0 Then
        lBufferPtr = AllocWStr(sBuffer)
    End If
    lInfoSize = LenB(uInfo)
    lOutPtr = AllocMem(lCount * lInfoSize)
    Call ZeroMemory(ByVal lOutPtr, lCount * lInfoSize)
    For lIdx = lFirst To m_lColumnCount
        uInfo.iOrdinal = lIdx
        uInfo.pTypeInfo = 0
        uInfo.columnid.uGuid = GuidFromString(STR_DBGUID_DEFAULT)
        If lIdx = 0 Then
            uInfo.pwszName = 0
            uInfo.dwFlags = DBCOLUMNFLAGS_ISBOOKMARK Or DBCOLUMNFLAGS_ISFIXEDLENGTH
            uInfo.ulColumnSize = LNG_BOOKMARK_SIZE
            uInfo.wType = DBTYPE_I4
            uInfo.bPrecision = 10
            uInfo.bScale = 0
            uInfo.columnid.uGuid = GuidFromString(STR_DBCOL_SPECIALCOL)
            uInfo.columnid.eKind = DBKIND_GUID_PROPID
            uInfo.columnid.uName = DBCOL_PROPID_BOOKMARK
        Else
            With m_aColumns(lIdx - 1)
                uInfo.pwszName = lBufferPtr + aOffset(lIdx) * 2
                uInfo.dwFlags = pvGetColumnFlags(m_aColumns(lIdx - 1))
                uInfo.ulColumnSize = .Size
                uInfo.wType = .DbType
                uInfo.bPrecision = .Precision
                uInfo.bScale = .Scale
                If .IdPropid <> 0 Then
                    pvInitColumnId uInfo.columnid, .IdPropid
                ElseIf lIdx > m_lColumnCount - m_lHiddenCount Then
                    '--- a DBCOL_SPECIALCOL id keeps a hidden column out of the ADO fields
                    uInfo.columnid.uGuid = GuidFromString(STR_DBCOL_SPECIALCOL)
                    uInfo.columnid.eKind = DBKIND_GUID_NAME
                    uInfo.columnid.uName = uInfo.pwszName
                Else
                    uInfo.columnid.eKind = DBKIND_NAME
                    uInfo.columnid.uName = uInfo.pwszName
                End If
            End With
        End If
        Call CopyMemory(ByVal lOutPtr + (lIdx - lFirst) * lInfoSize, uInfo, lInfoSize)
    Next
    Call PokePtr(lCountPtr, lCount)
    Call PokePtr(lInfoPtr, lOutPtr)
    Call PokePtr(lStringsBufferPtr, lBufferPtr)
    Exit Function
EH:
    frGetColumnInfo = ComError(FUNC_NAME)
End Function

Friend Function frMapColumnIDs(ByVal lCount As LongPtr, ByVal lColumnIdsPtr As LongPtr, ByVal lColumnsPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frMapColumnIDs"
    Dim uColumnId       As DBID
    Dim lIdSize         As Long
    Dim lIdx            As Long
    Dim lOrdinal        As Long
    Dim sName           As String
    Dim lJdx            As Long
    Dim lId             As Long
    Dim lGood           As Long
    Dim lBad            As Long

    On Error GoTo EH
    If lCount = 0 Then
        Exit Function
    End If
    If lColumnIdsPtr = NULL_PTR Or lColumnsPtr = NULL_PTR Then
        frMapColumnIDs = E_INVALIDARG
        Exit Function
    End If
    lIdSize = LenB(uColumnId)
    For lIdx = 0 To lCount - 1
        Call CopyMemory(uColumnId, ByVal lColumnIdsPtr + lIdx * lIdSize, lIdSize)
        lOrdinal = DB_INVALIDCOLUMN
        Select Case uColumnId.eKind
        Case DBKIND_NAME, DBKIND_GUID_NAME, DBKIND_PGUID_NAME
            sName = ToString(uColumnId.uName)
            For lJdx = 0 To m_lColumnCount - 1
                If StrComp(m_aColumns(lJdx).Name, sName, vbTextCompare) = 0 Then
                    lOrdinal = lJdx + 1
                    Exit For
                End If
            Next
        Case DBKIND_GUID_PROPID
            If m_eMode = ucsRsmKeyset And uColumnId.uName = DBCOL_PROPID_BOOKMARK Then
                If IsEqualGuid(uColumnId.uGuid, GuidFromString(STR_DBCOL_SPECIALCOL)) Then
                    lOrdinal = 0
                End If
            Else
                lId = pvGetColumnId(uColumnId)
                If lId <> 0 Then
                    For lJdx = 0 To m_lColumnCount - 1
                        If m_aColumns(lJdx).IdPropid = lId Then
                            lOrdinal = lJdx + 1
                            Exit For
                        End If
                    Next
                End If
            End If
        End Select
        Call PokePtr(lColumnsPtr + lIdx * PTR_SIZE, lOrdinal)
        If lOrdinal = DB_INVALIDCOLUMN Then
            lBad = lBad + 1
        Else
            lGood = lGood + 1
        End If
    Next
    frMapColumnIDs = pvGetResult(lGood, lBad)
    Exit Function
EH:
    frMapColumnIDs = ComError(FUNC_NAME)
End Function

'--- IColumnsRowset

Friend Function frGetAvailableColumns(ByVal lCountPtr As LongPtr, ByVal lColumnsPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetAvailableColumns"
    Dim aIds            As Variant
    Dim lIdSize         As Long
    Dim uId             As DBID
    Dim lOutPtr         As LongPtr
    Dim lIdx            As Long

    On Error GoTo EH
    If lCountPtr = NULL_PTR Or lColumnsPtr = NULL_PTR Then
        frGetAvailableColumns = E_INVALIDARG
        Exit Function
    End If
    aIds = pvGetOptionalColumnIds()
    lIdSize = LenB(uId)
    lOutPtr = AllocMem((UBound(aIds) + 1) * lIdSize)
    For lIdx = 0 To UBound(aIds)
        pvInitColumnId uId, aIds(lIdx)
        Call CopyMemory(ByVal lOutPtr + lIdx * lIdSize, uId, lIdSize)
    Next
    Call PokePtr(lCountPtr, UBound(aIds) + 1)
    Call PokePtr(lColumnsPtr, lOutPtr)
    Exit Function
EH:
    frGetAvailableColumns = ComError(FUNC_NAME)
End Function

'--- one row per column with the required metadata and the requested optional columns (all available when none)
Friend Function frGetColumnsRowset(ByVal lUnkOuterPtr As LongPtr, ByVal lCount As LongPtr, ByVal lColumnsPtr As LongPtr, ByVal lIidPtr As LongPtr, ByVal lSetCount As Long, ByVal lSetsPtr As LongPtr, ByVal lRowsetPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetColumnsRowset"
    Dim aRequired       As Variant
    Dim aOptional       As Variant
    Dim aIds()          As Long
    Dim lIdx            As Long
    Dim lIdCount        As Long
    Dim uId             As DBID
    Dim lId             As Long
    Dim aMeta()         As UcsOsqColumn
    Dim aValues()       As Variant
    Dim lCol            As Long
    Dim oRowset         As cOsqRowset

    On Error GoTo EH
    If lRowsetPtr = NULL_PTR Then
        frGetColumnsRowset = E_INVALIDARG
        Exit Function
    End If
    Call PokePtr(lRowsetPtr, NULL_PTR)
    If lUnkOuterPtr <> 0 Then
        frGetColumnsRowset = DB_E_NOAGGREGATION
        Exit Function
    End If
    aRequired = Array(DBCOLUMN_IDNAME, DBCOLUMN_GUID, DBCOLUMN_PROPID, DBCOLUMN_NAME, DBCOLUMN_NUMBER, DBCOLUMN_TYPE, DBCOLUMN_TYPEINFO, _
        DBCOLUMN_COLUMNSIZE, DBCOLUMN_PRECISION, DBCOLUMN_SCALE, DBCOLUMN_FLAGS)
    aOptional = pvGetOptionalColumnIds()
    ReDim aIds(0 To UBound(aRequired) + UBound(aOptional) + 1) As Long
    For lIdx = 0 To UBound(aRequired)
        aIds(lIdx) = aRequired(lIdx)
    Next
    lIdCount = UBound(aRequired) + 1
    If lCount = 0 Then
        For lIdx = 0 To UBound(aOptional)
            aIds(lIdCount) = aOptional(lIdx)
            lIdCount = lIdCount + 1
        Next
    Else
        For lIdx = 0 To lCount - 1
            Call CopyMemory(uId, ByVal lColumnsPtr + lIdx * LenB(uId), LenB(uId))
            lId = pvGetColumnId(uId)
            If Not pvIsInArray(aOptional, lId) Then
                frGetColumnsRowset = DB_E_BADCOLUMNID
                Exit Function
            End If
            If Not pvIsInArray(aIds, lId) Then
                aIds(lIdCount) = lId
                lIdCount = lIdCount + 1
            End If
        Next
    End If
    If pvIsInArray(aIds, DBCOLUMN_DEFAULTVALUE) Or pvIsInArray(aIds, DBCOLUMN_ISUNIQUE) Then
        pvLoadConstraints
    End If
    ReDim aMeta(0 To lIdCount - 1) As UcsOsqColumn
    ReDim aValues(0 To lIdCount - 1, 0 To m_lColumnCount - 1) As Variant
    For lCol = 0 To lIdCount - 1
        pvInitMetaColumn aMeta(lCol), aIds(lCol)
        For lIdx = 0 To m_lColumnCount - 1
            aValues(lCol, lIdx) = pvGetMetaValue(aIds(lCol), lIdx)
        Next
    Next
    Set oRowset = New cOsqRowset
    oRowset.frInitStatic m_oSession, aMeta, aValues, m_lColumnCount
    frGetColumnsRowset = oRowset.frQueryInterface(lIidPtr, lRowsetPtr)
    Exit Function
EH:
    frGetColumnsRowset = ComError(FUNC_NAME)
End Function

'--- IRowsetInfo

Friend Function frGetProperties(ByVal lIdSetCount As Long, ByVal lIdSetsPtr As LongPtr, ByVal lSetCountPtr As LongPtr, ByVal lSetsPtr As LongPtr) As Long
    frGetProperties = m_oProps.frGetProperties(lIdSetCount, lIdSetsPtr, lSetCountPtr, lSetsPtr, ucsPsmRowset Or ucsPsmOsqRowset)
End Function

Friend Function frGetReferencedRowset(ByVal lOrdinal As LongPtr, ByVal lIidPtr As LongPtr, ByVal lRowsetPtr As LongPtr) As Long
    If lRowsetPtr = NULL_PTR Then
        frGetReferencedRowset = E_INVALIDARG
        Exit Function
    End If
    Call PokePtr(lRowsetPtr, NULL_PTR)
    If lOrdinal < 0 Or lOrdinal > m_lColumnCount Or (lOrdinal = 0 And m_eMode <> ucsRsmKeyset) Then
        frGetReferencedRowset = DB_E_BADORDINAL
    ElseIf lOrdinal > 0 Then
        frGetReferencedRowset = DB_E_NOTAREFERENCECOLUMN
    Else
        frGetReferencedRowset = frQueryInterface(lIidPtr, lRowsetPtr)
    End If
End Function

Friend Function frGetSpecification(ByVal lIidPtr As LongPtr, ByVal lSpecificationPtr As LongPtr) As Long
    If lSpecificationPtr = NULL_PTR Then
        frGetSpecification = E_INVALIDARG
        Exit Function
    End If
    Call PokePtr(lSpecificationPtr, NULL_PTR)
    If Not m_oCommand Is Nothing Then
        frGetSpecification = m_oCommand.frQueryInterface(lIidPtr, lSpecificationPtr)
    Else
        frGetSpecification = m_oSession.frQueryInterface(lIidPtr, lSpecificationPtr)
    End If
End Function

'--- IRowsetIdentity

Friend Function frIsSameRow(ByVal hThisRow As LongPtr, ByVal hThatRow As LongPtr) As Long
    If Not pvIsValidRow(hThisRow) Or Not pvIsValidRow(hThatRow) Then
        frIsSameRow = DB_E_BADROWHANDLE
    ElseIf m_aRows(hThisRow - 1).Position <> m_aRows(hThatRow - 1).Position Then
        frIsSameRow = S_FALSE
    End If
End Function

'--- IRowsetChange

Friend Function frDeleteRows(ByVal hReserved As LongPtr, ByVal lCount As LongPtr, ByVal lRowsPtr As LongPtr, ByVal lStatusPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frDeleteRows"
    Dim lIdx            As Long
    Dim lStatus         As Long
    Dim lGood           As Long
    Dim lBad            As Long

    On Error GoTo EH
    If lCount = 0 Then
        Exit Function
    End If
    If lRowsPtr = NULL_PTR Then
        frDeleteRows = E_INVALIDARG
        Exit Function
    End If
    For lIdx = 0 To lCount - 1
        lStatus = pvDeleteRow(PeekPtr(lRowsPtr + lIdx * PTR_SIZE))
        If lStatusPtr <> NULL_PTR Then
            Call PokeLong(lStatusPtr + lIdx * 4, lStatus)
        End If
        If lStatus = DBROWSTATUS_S_OK Then
            lGood = lGood + 1
        Else
            lBad = lBad + 1
        End If
    Next
    frDeleteRows = pvGetResult(lGood, lBad)
    Exit Function
EH:
    frDeleteRows = ComError(FUNC_NAME)
End Function

Friend Function frSetData(ByVal hRow As LongPtr, ByVal hAccessor As LongPtr, ByVal lDataPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frSetData"
    Dim lPos            As Long
    Dim aOrdinals()     As Long
    Dim aValues()       As Variant
    Dim lCount          As Long
    Dim lPend           As Long
    Dim lIdx            As Long

    On Error GoTo EH
    If Not pvIsValidRow(hRow) Then
        frSetData = DB_E_BADROWHANDLE
        Exit Function
    End If
    frSetData = pvCheckAccessor(hAccessor, lDataPtr)
    If frSetData < 0 Then
        Exit Function
    End If
    lPos = m_aRows(hRow - 1).Position
    If pvIsDeletedPos(lPos) Then
        frSetData = DB_E_DELETEDROW
        Exit Function
    End If
    lCount = pvReadBindings(hAccessor, lDataPtr, aOrdinals, aValues)
    If lCount < 0 Then
        frSetData = DB_E_ERRORSOCCURRED
        Exit Function
    End If
    If lCount = 0 Then
        Exit Function
    End If
    lPend = pvFindPending(lPos)
    If lPend < 0 Then
        lPend = pvAddPending(lPos, DBPENDINGSTATUS_CHANGED)
    ElseIf m_aPending(lPend).Status = DBPENDINGSTATUS_DELETED Then
        frSetData = DB_E_DELETEDROW
        Exit Function
    End If
    For lIdx = 0 To lCount - 1
        m_aPending(lPend).Values(aOrdinals(lIdx) - 1) = aValues(lIdx)
        m_aPending(lPend).Changed(aOrdinals(lIdx) - 1) = True
    Next
    If Not m_bDeferred Then
        pvApplyImmediate lPend
    End If
    Exit Function
EH:
    frSetData = ComError(FUNC_NAME)
End Function

'--- a row inserted into a chapter is appended to it
Friend Function frInsertRow(ByVal hChapter As LongPtr, ByVal hAccessor As LongPtr, ByVal lDataPtr As LongPtr, ByVal lRowPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frInsertRow"
    Dim lChap           As Long
    Dim aOrdinals()     As Long
    Dim aValues()       As Variant
    Dim lCount          As Long
    Dim lPos            As Long
    Dim lPend           As Long
    Dim lIdx            As Long

    On Error GoTo EH
    If lRowPtr <> NULL_PTR Then
        Call PokePtr(lRowPtr, NULL_PTR)
    End If
    frInsertRow = pvGetChapterIndex(hChapter, lChap)
    If frInsertRow < 0 Then
        Exit Function
    End If
    frInsertRow = pvCheckAccessor(hAccessor, lDataPtr)
    If frInsertRow < 0 Then
        Exit Function
    End If
    lCount = pvReadBindings(hAccessor, lDataPtr, aOrdinals, aValues)
    If lCount < 0 Then
        frInsertRow = DB_E_ERRORSOCCURRED
        Exit Function
    End If
    '--- new rows go to the end of the keyset, the rowid is known after the INSERT
    If m_lKeyCount > UBound(m_aKeys) Then
        ReDim Preserve m_aKeys(0 To 2 * m_lKeyCount - 1) As Currency
    End If
    m_aKeys(m_lKeyCount) = 0
    m_lKeyCount = m_lKeyCount + 1
    m_lKeysVersion = m_lKeysVersion + 1
    lPos = m_lKeyCount
    lPend = pvAddPending(lPos, DBPENDINGSTATUS_NEW)
    For lIdx = 0 To lCount - 1
        m_aPending(lPend).Values(aOrdinals(lIdx) - 1) = aValues(lIdx)
        m_aPending(lPend).Changed(aOrdinals(lIdx) - 1) = True
    Next
    '--- written rows leave the chapters whose filter they do not match
    If lChap >= 0 Then
        pvAppendToChapter lChap, lPos
    End If
    If Not m_bDeferred Then
        pvApplyImmediate lPend
    End If
    If lRowPtr <> NULL_PTR Then
        Call PokePtr(lRowPtr, pvGetKeysetRow(lPos))
    End If
    Exit Function
EH:
    frInsertRow = ComError(FUNC_NAME)
End Function

'--- IRowsetUpdate

Friend Function frGetOriginalData(ByVal hRow As LongPtr, ByVal hAccessor As LongPtr, ByVal lDataPtr As LongPtr) As Long
    frGetOriginalData = frGetData(hRow, hAccessor, lDataPtr, Original:=True)
End Function

Friend Function frGetPendingRows(ByVal hReserved As LongPtr, ByVal lRowStatus As Long, ByVal lCountPtr As LongPtr, ByVal lRowsPtr As LongPtr, ByVal lStatusPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetPendingRows"
    Const PENDING_ALL   As Long = DBPENDINGSTATUS_NEW Or DBPENDINGSTATUS_CHANGED Or DBPENDINGSTATUS_DELETED
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim lRowArrayPtr    As LongPtr
    Dim lStatusArrayPtr As LongPtr
    Dim lOut            As Long

    On Error GoTo EH
    pvClearOut lCountPtr, lRowsPtr, lStatusPtr
    If (lRowStatus And Not PENDING_ALL) <> 0 Then
        frGetPendingRows = E_INVALIDARG
        Exit Function
    End If
    For lIdx = 0 To m_lPendingCount - 1
        If (m_aPending(lIdx).Status And lRowStatus) <> 0 Then
            lCount = lCount + 1
        End If
    Next
    If lCount = 0 Then
        frGetPendingRows = S_FALSE
        Exit Function
    End If
    If lRowsPtr <> NULL_PTR Then
        lRowArrayPtr = AllocMem(lCount * PTR_SIZE)
    End If
    If lStatusPtr <> NULL_PTR Then
        lStatusArrayPtr = AllocMem(lCount * 4)
    End If
    For lIdx = 0 To m_lPendingCount - 1
        If (m_aPending(lIdx).Status And lRowStatus) <> 0 Then
            If lRowArrayPtr <> 0 Then
                Call PokePtr(lRowArrayPtr + lOut * PTR_SIZE, pvGetKeysetRow(m_aPending(lIdx).Position))
            End If
            If lStatusArrayPtr <> 0 Then
                Call PokeLong(lStatusArrayPtr + lOut * 4, m_aPending(lIdx).Status)
            End If
            lOut = lOut + 1
        End If
    Next
    If lCountPtr <> NULL_PTR Then
        Call PokePtr(lCountPtr, lCount)
    End If
    If lRowsPtr <> NULL_PTR Then
        Call PokePtr(lRowsPtr, lRowArrayPtr)
    End If
    If lStatusPtr <> NULL_PTR Then
        Call PokePtr(lStatusPtr, lStatusArrayPtr)
    End If
    Exit Function
EH:
    frGetPendingRows = ComError(FUNC_NAME)
End Function

Friend Function frGetRowStatus(ByVal hReserved As LongPtr, ByVal lCount As LongPtr, ByVal lRowsPtr As LongPtr, ByVal lStatusPtr As LongPtr) As Long
    Dim lIdx            As Long
    Dim hRow            As LongPtr
    Dim lStatus         As Long
    Dim lPend           As Long
    Dim lGood           As Long
    Dim lBad            As Long

    If lCount = 0 Then
        Exit Function
    End If
    If lRowsPtr = NULL_PTR Or lStatusPtr = NULL_PTR Then
        frGetRowStatus = E_INVALIDARG
        Exit Function
    End If
    For lIdx = 0 To lCount - 1
        hRow = PeekPtr(lRowsPtr + lIdx * PTR_SIZE)
        lStatus = DBPENDINGSTATUS_INVALIDROW
        If pvIsValidRow(hRow) Then
            If Not pvIsDeletedPos(m_aRows(hRow - 1).Position) Then
                lStatus = DBPENDINGSTATUS_UNCHANGED
                lPend = pvFindPending(m_aRows(hRow - 1).Position)
                If lPend >= 0 Then
                    lStatus = m_aPending(lPend).Status
                End If
            End If
        End If
        Call PokeLong(lStatusPtr + lIdx * 4, lStatus)
        If lStatus = DBPENDINGSTATUS_INVALIDROW Then
            lBad = lBad + 1
        Else
            lGood = lGood + 1
        End If
    Next
    frGetRowStatus = pvGetResult(lGood, lBad)
End Function

Friend Function frUndo(ByVal hReserved As LongPtr, ByVal lCount As LongPtr, ByVal lRowsPtr As LongPtr, ByVal lCountPtr As LongPtr, ByVal lRowsOutPtr As LongPtr, ByVal lStatusOutPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frUndo"

    On Error GoTo EH
    frUndo = pvProcessPending(lCount, lRowsPtr, lCountPtr, lRowsOutPtr, lStatusOutPtr, Undo:=True)
    Exit Function
EH:
    frUndo = ComError(FUNC_NAME)
End Function

Friend Function frUpdate(ByVal hReserved As LongPtr, ByVal lCount As LongPtr, ByVal lRowsPtr As LongPtr, ByVal lCountPtr As LongPtr, ByVal lRowsOutPtr As LongPtr, ByVal lStatusOutPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frUpdate"

    On Error GoTo EH
    frUpdate = pvProcessPending(lCount, lRowsPtr, lCountPtr, lRowsOutPtr, lStatusOutPtr, Undo:=False)
    Exit Function
EH:
    frUpdate = ComError(FUNC_NAME)
End Function

'--- IRowsetResynch

'--- current values of a row in the table, the cached and pending values stay as they are
Friend Function frGetVisibleData(ByVal hRow As LongPtr, ByVal hAccessor As LongPtr, ByVal lDataPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetVisibleData"
    Dim lPos            As Long
    Dim aValues()       As Variant
    Dim lIdx            As Long
    Dim uBinding        As DBBINDING
    Dim lStatus         As Long
    Dim lGood           As Long
    Dim lBad            As Long

    On Error GoTo EH
    If Not pvIsValidRow(hRow) Then
        frGetVisibleData = DB_E_BADROWHANDLE
        Exit Function
    End If
    frGetVisibleData = pvCheckAccessor(hAccessor, lDataPtr)
    If frGetVisibleData < 0 Then
        Exit Function
    End If
    lPos = m_aRows(hRow - 1).Position
    If pvIsPendingNew(lPos) Then
        frGetVisibleData = DB_E_NEWLYINSERTED
        Exit Function
    End If
    If pvIsDeletedPos(lPos) Or Not pvReadTableRow(lPos, aValues) Then
        frGetVisibleData = DB_E_DELETEDROW
        Exit Function
    End If
    For lIdx = 0 To m_oAccessors.frBindingCount(hAccessor) - 1
        m_oAccessors.frGetBinding hAccessor, lIdx, uBinding
        If uBinding.iOrdinal = 0 Then
            lStatus = SetBindingValue(uBinding, lDataPtr, CLng(lPos))
        Else
            lStatus = SetBindingValue(uBinding, lDataPtr, aValues(uBinding.iOrdinal - 1))
        End If
        Select Case lStatus
        Case DBSTATUS_S_OK, DBSTATUS_S_ISNULL, DBSTATUS_S_TRUNCATED
            lGood = lGood + 1
        Case Else
            lBad = lBad + 1
        End Select
    Next
    frGetVisibleData = pvGetResult(lGood, lBad)
    Exit Function
EH:
    frGetVisibleData = ComError(FUNC_NAME)
End Function

'--- reads rows again from the table and drops their pending changes, no rows means all rows with live handles
Friend Function frResynchRows(ByVal lCount As LongPtr, ByVal lRowsPtr As LongPtr, ByVal lCountPtr As LongPtr, ByVal lRowsOutPtr As LongPtr, ByVal lStatusOutPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frResynchRows"
    Dim aRows()         As LongPtr
    Dim lIdx            As Long
    Dim lRowArrayPtr    As LongPtr
    Dim lStatusArrayPtr As LongPtr
    Dim lStatus         As Long
    Dim lGood           As Long
    Dim lBad            As Long

    On Error GoTo EH
    pvClearOut lCountPtr, lRowsOutPtr, lStatusOutPtr
    If lCount > 0 And lRowsPtr = NULL_PTR Then
        frResynchRows = E_INVALIDARG
        Exit Function
    End If
    If lCount = 0 Then
        lCount = pvGetLiveRows(aRows)
    Else
        ReDim aRows(0 To lCount - 1) As LongPtr
        For lIdx = 0 To lCount - 1
            aRows(lIdx) = PeekPtr(lRowsPtr + lIdx * PTR_SIZE)
        Next
    End If
    If lCount = 0 Then
        Exit Function
    End If
    If lRowsOutPtr <> NULL_PTR Then
        lRowArrayPtr = AllocMem(lCount * PTR_SIZE)
    End If
    If lStatusOutPtr <> NULL_PTR Then
        lStatusArrayPtr = AllocMem(lCount * 4)
    End If
    For lIdx = 0 To lCount - 1
        lStatus = pvResynchRow(aRows(lIdx))
        If lRowArrayPtr <> 0 Then
            If lStatus <> DBROWSTATUS_E_INVALID Then
                m_aRows(aRows(lIdx) - 1).RefCount = m_aRows(aRows(lIdx) - 1).RefCount + 1
            End If
            Call PokePtr(lRowArrayPtr + lIdx * PTR_SIZE, aRows(lIdx))
        End If
        If lStatusArrayPtr <> 0 Then
            Call PokeLong(lStatusArrayPtr + lIdx * 4, lStatus)
        End If
        If lStatus = DBROWSTATUS_S_OK Then
            lGood = lGood + 1
        Else
            lBad = lBad + 1
        End If
    Next
    If lCountPtr <> NULL_PTR Then
        Call PokePtr(lCountPtr, lCount)
    End If
    If lRowsOutPtr <> NULL_PTR Then
        Call PokePtr(lRowsOutPtr, lRowArrayPtr)
    End If
    If lStatusOutPtr <> NULL_PTR Then
        Call PokePtr(lStatusOutPtr, lStatusArrayPtr)
    End If
    frResynchRows = pvGetResult(lGood, lBad)
    Exit Function
EH:
    frResynchRows = ComError(FUNC_NAME)
End Function

'--- IRowsetCurrentIndex

Friend Function frGetIndexInfo(ByVal lKeyColumnsPtr As LongPtr, ByVal lColumnDescPtr As LongPtr, ByVal lPropSetCountPtr As LongPtr, ByVal lPropSetsPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetIndexInfo"
    Dim uDesc           As DBINDEXCOLUMNDESC
    Dim lDescPtr        As LongPtr
    Dim lIdx            As Long

    On Error GoTo EH
    If lKeyColumnsPtr = NULL_PTR Or lColumnDescPtr = NULL_PTR Or lPropSetCountPtr = NULL_PTR Or lPropSetsPtr = NULL_PTR Then
        frGetIndexInfo = E_INVALIDARG
        Exit Function
    End If
    Call PokePtr(lKeyColumnsPtr, NULL_PTR)
    Call PokePtr(lColumnDescPtr, NULL_PTR)
    Call PokeLong(lPropSetCountPtr, 0)
    Call PokePtr(lPropSetsPtr, NULL_PTR)
    If m_lIndexColumnCount = 0 Then
        frGetIndexInfo = DB_E_NOINDEX
        Exit Function
    End If
    lDescPtr = AllocMem(m_lIndexColumnCount * LenB(uDesc))
    For lIdx = 0 To m_lIndexColumnCount - 1
        uDesc.pColumnID = pvAllocNameId(m_aIndexColumns(lIdx).Name)
        uDesc.eIndexColOrder = IIf(m_aIndexColumns(lIdx).Descending, DBINDEX_COL_ORDER_DESC, DBINDEX_COL_ORDER_ASC)
        Call CopyMemory(ByVal lDescPtr + lIdx * LenB(uDesc), uDesc, LenB(uDesc))
    Next
    Call PokePtr(lKeyColumnsPtr, m_lIndexColumnCount)
    Call PokePtr(lColumnDescPtr, lDescPtr)
    Exit Function
EH:
    frGetIndexInfo = ComError(FUNC_NAME)
End Function

'--- positions the next fetch on the row the seek lands on in the order of the current index
Friend Function frSeek(ByVal hAccessor As LongPtr, ByVal lKeyCount As LongPtr, ByVal lDataPtr As LongPtr, ByVal lOptions As Long) As Long
    Const FUNC_NAME     As String = "frSeek"
    Dim aKeys()         As Variant
    Dim aBound()        As Boolean
    Dim lIdx            As Long
    Dim uBinding        As DBBINDING
    Dim lKey            As Long
    Dim lStatus         As Long
    Dim lPos            As Long

    On Error GoTo EH
    If m_lIndexColumnCount = 0 Then
        frSeek = DB_E_NOINDEX
        Exit Function
    End If
    frSeek = pvCheckAccessor(hAccessor, lDataPtr)
    If frSeek < 0 Then
        Exit Function
    End If
    If lKeyCount < 1 Or lKeyCount > m_lIndexColumnCount Or lDataPtr = NULL_PTR Then
        frSeek = E_INVALIDARG
        Exit Function
    End If
    Select Case lOptions
    Case DBSEEK_FIRSTEQ, DBSEEK_LASTEQ, DBSEEK_AFTEREQ, DBSEEK_AFTER, DBSEEK_BEFOREEQ, DBSEEK_BEFORE
    Case Else
        frSeek = E_INVALIDARG
        Exit Function
    End Select
    '--- ADO binds all key columns, only the first lKeyCount ones hold values
    ReDim aKeys(0 To m_lIndexColumnCount - 1) As Variant
    ReDim aBound(0 To m_lIndexColumnCount - 1) As Boolean
    For lIdx = 0 To m_oAccessors.frBindingCount(hAccessor) - 1
        m_oAccessors.frGetBinding hAccessor, lIdx, uBinding
        lKey = pvGetKeyIndex(uBinding.iOrdinal)
        If lKey >= 0 And lKey < lKeyCount Then
            lStatus = GetBindingValue(uBinding, lDataPtr, aKeys(lKey))
            If lStatus <> DBSTATUS_S_OK Then
                If (uBinding.dwPart And DBPART_STATUS) <> 0 Then
                    Call PokeLong(lDataPtr + uBinding.obStatus, lStatus)
                End If
                frSeek = DB_E_ERRORSOCCURRED
                Exit Function
            End If
            aKeys(lKey) = GetColumnBindValue(aKeys(lKey), m_aColumnTypes(uBinding.iOrdinal), m_eValueFlags)
            aBound(lKey) = True
        End If
    Next
    For lIdx = 0 To lKeyCount - 1
        If Not aBound(lIdx) Then
            frSeek = DB_E_BADBINDINFO
            Exit Function
        End If
    Next
    lPos = pvSeekPosition(aKeys, lKeyCount, lOptions)
    If lPos = 0 Then
        frSeek = DB_E_NOTFOUND
        Exit Function
    End If
    m_lFetchPos = lPos - 1
    Exit Function
EH:
    frSeek = ComError(FUNC_NAME)
End Function

Friend Function frGetIndex(ByVal lIndexIdPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetIndex"

    On Error GoTo EH
    If lIndexIdPtr = NULL_PTR Then
        frGetIndex = E_INVALIDARG
        Exit Function
    End If
    Call PokePtr(lIndexIdPtr, NULL_PTR)
    If LenB(m_sIndexName) <> 0 Then
        Call PokePtr(lIndexIdPtr, pvAllocNameId(m_sIndexName))
    End If
    Exit Function
EH:
    frGetIndex = ComError(FUNC_NAME)
End Function

'--- orders the keyset by an index of the table (by rowid for a NULL index), held rows move to their new positions
Friend Function frSetIndex(ByVal lIndexIdPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frSetIndex"
    Dim uIndexId        As DBID
    Dim sIndex          As String
    Dim aRows()         As LongPtr
    Dim lLive           As Long
    Dim aRowids()       As Currency
    Dim lIdx            As Long
    Dim aOldKeys()      As Currency

    On Error GoTo EH
    If lIndexIdPtr <> NULL_PTR Then
        Call CopyMemory(uIndexId, ByVal lIndexIdPtr, LenB(uIndexId))
        '--- ADO clears rs.Index with a NULL name
        If uIndexId.eKind <> DBKIND_NAME Then
            frSetIndex = DB_E_NOINDEX
            Exit Function
        End If
        sIndex = ToString(uIndexId.uName)
    End If
    TraceLog "    index " & sIndex
    If m_lPendingCount > 0 Then
        frSetIndex = DB_E_PENDINGCHANGES
        Exit Function
    End If
    If Not pvLoadIndex(sIndex) Then
        frSetIndex = DB_E_NOINDEX
        Exit Function
    End If
    lLive = pvGetLiveRows(aRows)
    ReDim aRowids(0 To lLive) As Currency
    For lIdx = 0 To lLive - 1
        With m_aRows(aRows(lIdx) - 1)
            If .Position > 0 Then
                aRowids(lIdx) = m_aKeys(.Position - 1)
            End If
            .BlockSlot = -1
        End With
    Next
    aOldKeys = m_aKeys
    pvLoadKeys m_oSession.frDbHandle
    m_lDeletedCount = 0
    pvInitBlocks
    m_lNextKey = 0
    m_lFetchPos = 0
    '--- a held row gone from the table gets position 0 and reads as deleted
    For lIdx = 0 To lLive - 1
        m_aRows(aRows(lIdx) - 1).Position = pvFindKeyPos(aRowids(lIdx))
    Next
    pvRemapChapters aOldKeys
    Exit Function
EH:
    frSetIndex = ComError(FUNC_NAME)
End Function

'--- IConnectionPointContainer

Friend Function frEnumConnectionPoints(ByVal lEnumPtr As LongPtr) As Long
    frEnumConnectionPoints = E_NOTIMPL
End Function

Friend Function frFindConnectionPoint(ByVal lIidPtr As LongPtr, ByVal lPointPtr As LongPtr) As Long
    If lPointPtr <> NULL_PTR Then
        Call PokePtr(lPointPtr, NULL_PTR)
    End If
    frFindConnectionPoint = CONNECT_E_NOCONNECTION
End Function

'--- returns the type ("table" or "view") and sets m_sTableSql, empty when there is no such object
Private Function pvResolveTable(sTable As String) As String
    Dim aParts()        As String
    Dim lCount          As Long
    Dim vSchema         As Variant
    Dim vType           As Variant

    lCount = pvSplitName(sTable, aParts)
    If lCount = 1 Then
        For Each vSchema In Array("main", "temp")
            vType = pvQueryType(CStr(vSchema), aParts(0))
            If Not IsEmpty(vType) Then
                m_sTableSql = QuoteIdentifier(CStr(vSchema)) & "." & QuoteIdentifier(aParts(0))
                m_sSchemaName = vSchema
                m_sTableName = aParts(0)
                pvResolveTable = vType
                Exit Function
            End If
        Next
    ElseIf lCount = 2 Then
        vType = pvQueryType(aParts(0), aParts(1))
        If Not IsEmpty(vType) Then
            m_sTableSql = QuoteIdentifier(aParts(0)) & "." & QuoteIdentifier(aParts(1))
            m_sSchemaName = aParts(0)
            m_sTableName = aParts(1)
            pvResolveTable = vType
        End If
    End If
End Function

Private Function pvQueryType(sSchema As String, sName As String) As Variant
    Dim hDb             As LongPtr
    Dim sSql            As String
    Dim hStmt           As LongPtr

    hDb = m_oSession.frDbHandle
    sSql = "SELECT type FROM " & QuoteIdentifier(sSchema) & ".sqlite_master WHERE type IN ('table', 'view') AND name = " & QuoteString(sName) & " COLLATE NOCASE"
    '--- an unknown schema does not compile
    hStmt = SqliteTryPrepare(hDb, sSql)
    If hStmt = 0 Then
        Exit Function
    End If
    SqliteFinalize hStmt
    pvQueryType = SqliteQueryValue(hDb, sSql)
End Function

'--- splits schema.table honoring "", [] and `` quoting, returns the number of parts
Private Function pvSplitName(sName As String, aParts() As String) As Long
    Dim lIdx            As Long
    Dim sChar           As String
    Dim sClose          As String
    Dim sPart           As String

    ReDim aParts(0 To 2) As String
    For lIdx = 1 To Len(sName)
        sChar = Mid$(sName, lIdx, 1)
        If LenB(sClose) <> 0 Then
            If sChar = sClose Then
                If Mid$(sName, lIdx + 1, 1) = sClose And sClose <> "]" Then
                    sPart = sPart & sChar
                    lIdx = lIdx + 1
                Else
                    sClose = vbNullString
                End If
            Else
                sPart = sPart & sChar
            End If
        ElseIf sChar = """" Or sChar = "`" Then
            sClose = sChar
        ElseIf sChar = "[" Then
            sClose = "]"
        ElseIf sChar = "." Then
            If pvSplitName > 1 Then
                pvSplitName = 0
                Exit Function
            End If
            aParts(pvSplitName) = sPart
            pvSplitName = pvSplitName + 1
            sPart = vbNullString
        Else
            sPart = sPart & sChar
        End If
    Next
    aParts(pvSplitName) = sPart
    pvSplitName = pvSplitName + 1
End Function

'--- a table opened with Drop Table On Release or a temp table named #... goes away with its last rowset
Private Function pvIsDropTable(sType As String, oRequested As cOsqProperties) As Boolean
    If sType <> "table" Then
        Exit Function
    End If
    If oRequested.frValue(ucsPsOsqRowset, DBPROP_OSQ_DROPTABLE) = True Then
        pvIsDropTable = True
    ElseIf StrComp(m_sSchemaName, "temp", vbTextCompare) = 0 Then
        pvIsDropTable = (Left$(m_sTableName, 1) = "#")
    End If
End Function

Private Function pvNeedsScrolling(oRequested As cOsqProperties) As Boolean
    Dim vID             As Variant

    For Each vID In Array(DBPROP_IRowsetLocate, DBPROP_IRowsetScroll, DBPROP_BOOKMARKS, DBPROP_CANSCROLLBACKWARDS, DBPROP_CANFETCHBACKWARDS, DBPROP_IRowsetIdentity)
        If oRequested.frValue(ucsPsRowset, vID) = True Then
            pvNeedsScrolling = True
            Exit Function
        End If
    Next
End Function

'--- copies the view or WITHOUT ROWID table in m_sTableSql to a temp table with the same column names and declared types,
'--- the temp schema stays writable on read-only connections
Private Sub pvCreateSnapshot(ByVal hDb As LongPtr)
    Const FUNC_NAME     As String = "pvCreateSnapshot"
    Dim hStmt           As LongPtr
    Dim lIdx            As Long
    Dim sColumns        As String
    Dim sName           As String

    On Error GoTo EH
    hStmt = SqlitePrepare(hDb, "SELECT * FROM " & m_sTableSql)
    For lIdx = 0 To stub_sqlite3_column_count(hStmt) - 1
        sColumns = sColumns & IIf(lIdx > 0, ", ", vbNullString) & QuoteIdentifier(SqliteColumnName(hStmt, lIdx)) & " " & SqliteColumnDeclType(hStmt, lIdx)
    Next
    SqliteFinalize hStmt
    sName = "temp." & QuoteIdentifier("osq_snapshot_" & Hex$(ObjPtr(Me)))
    SqliteExec hDb, "DROP TABLE IF EXISTS " & sName & ";CREATE TABLE " & sName & " (" & sColumns & ")"
    m_sSnapshotSql = sName
    SqliteAddTableOwner hDb, sName, "DROP TABLE IF EXISTS " & sName
    SqliteExec hDb, "INSERT INTO " & sName & " SELECT * FROM " & m_sTableSql
    m_sTableSql = sName
    Exit Sub
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Sub

'--- copies the rows left in m_hStmt to a temp table with positional column names and the declared types,
'--- then releases the statement
Private Sub pvCopyStatement(ByVal hDb As LongPtr)
    Const FUNC_NAME     As String = "pvCopyStatement"
    Dim lIdx            As Long
    Dim sColumns        As String
    Dim sValues         As String
    Dim sName           As String
    Dim hInsert         As LongPtr

    On Error GoTo EH
    For lIdx = 0 To m_lColumnCount - 1
        sColumns = sColumns & IIf(lIdx > 0, ", ", vbNullString) & "c" & lIdx + 1 & " " & m_aColumns(lIdx).DeclType
        sValues = sValues & IIf(lIdx > 0, ", ?", "?")
    Next
    sName = "temp." & QuoteIdentifier("osq_snapshot_" & Hex$(ObjPtr(Me)))
    SqliteExec hDb, "DROP TABLE IF EXISTS " & sName & ";CREATE TABLE " & sName & " (" & sColumns & ")"
    m_sSnapshotSql = sName
    SqliteAddTableOwner hDb, sName, "DROP TABLE IF EXISTS " & sName
    m_sTableSql = sName
    hInsert = SqlitePrepare(hDb, "INSERT INTO " & sName & " VALUES (" & sValues & ")")
    Do While m_bHasRow
        For lIdx = 0 To m_lColumnCount - 1
            Call stub_sqlite3_bind_value(hInsert, lIdx + 1, stub_sqlite3_column_value(m_hStmt, lIdx))
        Next
        SqliteStep hDb, hInsert
        SqliteReset hInsert
        m_bHasRow = SqliteStep(hDb, m_hStmt)
    Loop
    SqliteFinalize hInsert
    SqliteFinalize m_hStmt
    Exit Sub
EH:
    SqliteFinalize hInsert
    RaiseError FUNC_NAME
End Sub

'--- rowid alias not shadowed by a real column, empty for WITHOUT ROWID tables
Private Function pvGetRowidName(ByVal hDb As LongPtr) As String
    Dim vName           As Variant
    Dim hStmt           As LongPtr
    Dim lIdx            As Long
    Dim bShadowed       As Boolean

    For Each vName In Array("rowid", "_rowid_", "oid")
        hStmt = SqliteTryPrepare(hDb, "SELECT " & vName & ", * FROM " & m_sTableSql)
        If hStmt <> 0 Then
            bShadowed = False
            For lIdx = 1 To stub_sqlite3_column_count(hStmt) - 1
                If StrComp(SqliteColumnName(hStmt, lIdx), vName, vbTextCompare) = 0 Then
                    bShadowed = True
                End If
            Next
            SqliteFinalize hStmt
            If Not bShadowed Then
                pvGetRowidName = vName
                Exit Function
            End If
        End If
    Next
End Function

Private Sub pvFixProps()
    Dim bKeyset         As Boolean
    Dim vID             As Variant

    bKeyset = (m_eMode = ucsRsmKeyset)
    With m_oProps
        For Each vID In Array(DBPROP_BOOKMARKS, DBPROP_CANFETCHBACKWARDS, DBPROP_CANSCROLLBACKWARDS, DBPROP_IRowsetLocate, DBPROP_IRowsetScroll, _
                DBPROP_IRowsetIdentity, DBPROP_ORDEREDBOOKMARKS, DBPROP_QUICKRESTART, DBPROP_BOOKMARKSKIPPED, DBPROP_IRowsetResynch, _
                DBPROP_IRowsetView, DBPROP_IChapteredRowset, DBPROP_IRowsetFind)
            .frFix ucsPsRowset, vID, bKeyset
        Next
        For Each vID In Array(DBPROP_IRowsetChange, DBPROP_OWNINSERT, DBPROP_OWNUPDATEDELETE, DBPROP_CHANGEINSERTEDROWS, DBPROP_REMOVEDELETED)
            .frFix ucsPsRowset, vID, m_bUpdatable
        Next
        .frFix ucsPsRowset, DBPROP_IRowsetUpdate, m_bDeferred
        .frFix ucsPsRowset, DBPROP_IColumnsRowset, Not m_bStatic
        .frFix ucsPsRowset, DBPROP_IRowsetIndex, m_bIndexable
        .frFix ucsPsRowset, DBPROP_IRowsetCurrentIndex, m_bIndexable
        For Each vID In Array(DBPROP_IRowsetRefresh, _
                DBPROP_IRowsetBookmark, DBPROP_IConnectionPointContainer, _
                DBPROP_ISequentialStream, DBPROP_IStream, DBPROP_IStorage, DBPROP_ILockBytes, DBPROP_IMultipleResults, _
                DBPROP_OTHERINSERT, DBPROP_LITERALBOOKMARKS, DBPROP_LITERALIDENTITY, DBPROP_MAYWRITECOLUMN)
            .frFix ucsPsRowset, vID, False
        Next
        For Each vID In Array(DBPROP_CANHOLDROWS, DBPROP_IMMOBILEROWS, DBPROP_SERVERCURSOR, DBPROP_IRowset, DBPROP_IAccessor, _
                DBPROP_IColumnsInfo, DBPROP_IConvertType, DBPROP_IRowsetInfo, DBPROP_ISupportErrorInfo)
            .frFix ucsPsRowset, vID, True
        Next
        .frFix ucsPsRowset, DBPROP_UPDATABILITY, IIf(m_bUpdatable, DBPROPVAL_UP_CHANGE Or DBPROPVAL_UP_DELETE Or DBPROPVAL_UP_INSERT, 0&)
        .frFix ucsPsRowset, DBPROP_BOOKMARKTYPE, CLng(DBPROPVAL_BMK_NUMERIC)
        .frFix ucsPsRowset, DBPROP_MAXOPENROWS, 0&
        '--- LM_SINGLEROW makes ADO report every lock type as pessimistic
        .frFix ucsPsRowset, DBPROP_LOCKMODE, CLng(DBPROPVAL_LM_NONE)
    End With
End Sub

Private Sub pvCreateHeader()
    If m_bUpdatable Then
        m_lHeaderPtr = ComCreateObject(ObjPtr(Me), Array(ucsIfcRowsetScroll, ucsIfcRowsetAccessor, ucsIfcRowsetColumnsInfo, ucsIfcRowsetConvertType, _
            ucsIfcRowsetInfo, ucsIfcRowsetIdentity, IIf(m_bDeferred, ucsIfcRowsetUpdate, ucsIfcRowsetChange), ucsIfcRowsetResynch, ucsIfcRowsetIndex, _
            ucsIfcRowsetFind, ucsIfcRowsetView, ucsIfcChapteredRowset, ucsIfcRowsetColumnsRowset, ucsIfcSupportErrorInfo))
    ElseIf m_bIndexable Then
        m_lHeaderPtr = ComCreateObject(ObjPtr(Me), Array(ucsIfcRowsetScroll, ucsIfcRowsetAccessor, ucsIfcRowsetColumnsInfo, ucsIfcRowsetConvertType, _
            ucsIfcRowsetInfo, ucsIfcRowsetIdentity, ucsIfcRowsetResynch, ucsIfcRowsetIndex, ucsIfcRowsetFind, ucsIfcRowsetView, ucsIfcChapteredRowset, _
            ucsIfcRowsetColumnsRowset, ucsIfcSupportErrorInfo))
    ElseIf m_eMode = ucsRsmKeyset Then
        m_lHeaderPtr = ComCreateObject(ObjPtr(Me), Array(ucsIfcRowsetScroll, ucsIfcRowsetAccessor, ucsIfcRowsetColumnsInfo, ucsIfcRowsetConvertType, _
            ucsIfcRowsetInfo, ucsIfcRowsetIdentity, ucsIfcRowsetResynch, ucsIfcRowsetFind, ucsIfcRowsetView, ucsIfcChapteredRowset, ucsIfcRowsetColumnsRowset, _
            ucsIfcSupportErrorInfo))
    ElseIf m_bStatic Then
        m_lHeaderPtr = ComCreateObject(ObjPtr(Me), Array(ucsIfcRowset, ucsIfcRowsetAccessor, ucsIfcRowsetColumnsInfo, ucsIfcRowsetConvertType, _
            ucsIfcRowsetInfo, ucsIfcSupportErrorInfo))
    Else
        m_lHeaderPtr = ComCreateObject(ObjPtr(Me), Array(ucsIfcRowset, ucsIfcRowsetAccessor, ucsIfcRowsetColumnsInfo, ucsIfcRowsetConvertType, _
            ucsIfcRowsetInfo, ucsIfcRowsetColumnsRowset, ucsIfcSupportErrorInfo))
    End If
End Sub

'--- column names and types from hStmt starting at lFirstCol, untyped columns use a sample value
Private Sub pvLoadColumns(ByVal hStmt As LongPtr, ByVal lFirstCol As Long, ByVal SampleTable As Boolean)
    Dim lIdx            As Long
    Dim lValueType      As Long
    Dim lTextSize       As Long

    lTextSize = m_oSession.frDataSource.frTextColumnSize
    m_bRc6Compat = m_oSession.frDataSource.frRc6Compat
    m_eValueFlags = m_oSession.frDataSource.frValueFlags
    m_lColumnCount = stub_sqlite3_column_count(hStmt) - lFirstCol
    ReDim m_aColumns(0 To m_lColumnCount) As UcsOsqColumn
    ReDim m_aColumnTypes(0 To m_lColumnCount) As Long
    m_aColumnTypes(0) = DBTYPE_I4
    For lIdx = 0 To m_lColumnCount - 1
        With m_aColumns(lIdx)
            .Name = SqliteColumnName(hStmt, lFirstCol + lIdx)
            .DeclType = SqliteColumnDeclType(hStmt, lFirstCol + lIdx)
            lValueType = 0
            If LenB(.DeclType) = 0 Then
                If SampleTable Then
                    lValueType = pvSampleValueType(.Name)
                ElseIf m_bHasRow Then
                    lValueType = stub_sqlite3_column_type(hStmt, lFirstCol + lIdx)
                End If
            End If
        End With
        InitColumnType m_aColumns(lIdx), lValueType, lTextSize, Rc6Compat:=m_bRc6Compat, IntegerAsBigInt:=m_oSession.frDataSource.frIntegerAsBigInt
        m_aColumnTypes(lIdx + 1) = m_aColumns(lIdx).DbType
        If LenB(m_sSnapshotSql) = 0 Then
            pvLoadOrigin hStmt, lFirstCol + lIdx, m_aColumns(lIdx)
        End If
    Next
End Sub

'--- base table, column, key and NOT NULL flags of a result column, empty for expressions
Private Sub pvLoadOrigin(ByVal hStmt As LongPtr, ByVal lCol As Long, uCol As UcsOsqColumn)
    Dim baSchema()      As Byte
    Dim baTable()       As Byte
    Dim baColumn()      As Byte
    Dim lDeclTypePtr    As LongPtr
    Dim lNotNull        As Long
    Dim lPrimaryKey     As Long
    Dim lAutoInc        As Long
    Dim sSql            As String

    uCol.BaseColumn = ToString(stub_sqlite3_column_origin_name16(hStmt, lCol))
    If LenB(uCol.BaseColumn) = 0 Then
        Exit Sub
    End If
    uCol.BaseSchema = ToString(stub_sqlite3_column_database_name16(hStmt, lCol))
    uCol.BaseTable = ToString(stub_sqlite3_column_table_name16(hStmt, lCol))
    baSchema = ToUtf8Array(uCol.BaseSchema)
    baTable = ToUtf8Array(uCol.BaseTable)
    baColumn = ToUtf8Array(uCol.BaseColumn)
    If stub_sqlite3_table_column_metadata(m_oSession.frDbHandle, VarPtr(baSchema(0)), VarPtr(baTable(0)), VarPtr(baColumn(0)), VarPtr(lDeclTypePtr), 0, _
            VarPtr(lNotNull), VarPtr(lPrimaryKey), VarPtr(lAutoInc)) <> SQLITE_OK Then
        Exit Sub
    End If
    uCol.IsKey = (lPrimaryKey <> 0)
    uCol.IsAutoIncrement = (lAutoInc <> 0)
    '--- NOT NULL columns cannot be set to NULL, an outer join can still read NULL from them
    If lNotNull <> 0 Then
        uCol.Flags = uCol.Flags And Not DBCOLUMNFLAGS_ISNULLABLE
    End If
    '--- a single INTEGER PRIMARY KEY column is the rowid, filled in on INSERT like an identity
    If uCol.IsKey And Not uCol.IsAutoIncrement And UCase$(Utf8ToString(lDeclTypePtr)) = "INTEGER" Then
        sSql = "SELECT count(*) FROM pragma_table_info(" & QuoteString(uCol.BaseTable) & ", " & QuoteString(uCol.BaseSchema) & ") WHERE pk > 0"
        uCol.IsAutoIncrement = (SqliteQueryValue(m_oSession.frDbHandle, sSql) = 1)
    End If
End Sub

Private Function pvHasKeyColumn() As Boolean
    Dim lIdx            As Long

    For lIdx = 0 To m_lColumnCount - 1
        If m_aColumns(lIdx).IsKey Then
            pvHasKeyColumn = True
            Exit Function
        End If
    Next
End Function

Private Function pvGetOptionalColumnIds() As Variant
    pvGetOptionalColumnIds = Array(DBCOLUMN_BASECATALOGNAME, DBCOLUMN_BASESCHEMANAME, DBCOLUMN_BASETABLENAME, DBCOLUMN_BASECOLUMNNAME, _
        DBCOLUMN_KEYCOLUMN, DBCOLUMN_ISAUTOINCREMENT, DBCOLUMN_DEFAULTVALUE, DBCOLUMN_ISUNIQUE, LNG_ID_COLUMNTYPE, LNG_ID_ORIGINALDATATYPE)
End Function

'--- DBID of a column of the columns rowset, the provider's own columns (negative ids) have a GUID of their own
Private Sub pvInitColumnId(uId As DBID, ByVal lId As Long)
    If lId < 0 Then
        uId.uGuid = GuidFromString(STR_OSQ_COLUMNGUID)
        uId.uName = -lId
    Else
        uId.uGuid = GuidFromString(STR_DBCIDGUID)
        uId.uName = lId
    End If
    uId.eKind = DBKIND_GUID_PROPID
End Sub

'--- id of a column of the columns rowset from its DBID, 0 when it is not one
Private Function pvGetColumnId(uId As DBID) As Long
    If uId.eKind <> DBKIND_GUID_PROPID Then
        Exit Function
    End If
    If IsEqualGuid(uId.uGuid, GuidFromString(STR_DBCIDGUID)) Then
        pvGetColumnId = uId.uName
    ElseIf IsEqualGuid(uId.uGuid, GuidFromString(STR_OSQ_COLUMNGUID)) Then
        pvGetColumnId = -uId.uName
    End If
End Function

'--- defaults and single-column uniqueness of the base columns, loaded once when the columns rowset asks for them
Private Sub pvLoadConstraints()
    Dim hDb             As LongPtr
    Dim lIdx            As Long
    Dim sTable          As String
    Dim sSql            As String

    If m_bConstraintsLoaded Then
        Exit Sub
    End If
    m_bConstraintsLoaded = True
    hDb = m_oSession.frDbHandle
    For lIdx = 0 To m_lColumnCount - 1
        With m_aColumns(lIdx)
            If LenB(.BaseColumn) <> 0 Then
                sTable = QuoteString(.BaseTable) & ", " & QuoteString(.BaseSchema)
                sSql = "SELECT dflt_value FROM pragma_table_info(" & sTable & ") WHERE name = " & QuoteString(.BaseColumn)
                .DefaultValue = SqliteQueryValue(hDb, sSql)
                '--- the rowid is unique without an index, other keys and UNIQUE constraints have a unique index
                sSql = "SELECT count(*) FROM pragma_index_list(" & sTable & ") AS l WHERE l.""unique"" = 1" & _
                    " AND (SELECT count(*) FROM pragma_index_info(l.name, " & QuoteString(.BaseSchema) & ")) = 1" & _
                    " AND (SELECT name FROM pragma_index_info(l.name, " & QuoteString(.BaseSchema) & ")) = " & QuoteString(.BaseColumn)
                .IsUnique = (.IsKey And .IsAutoIncrement)
                If Not .IsUnique Then
                    .IsUnique = (SqliteQueryValue(hDb, sSql) > 0)
                End If
            End If
        End With
    Next
End Sub

'--- RC6's cField.ColumnType of a column type, untyped columns without a value are NULL
Private Function pvGetFieldType(ByVal lDbType As Long) As UcsOsqFieldType
    Select Case lDbType
    Case DBTYPE_UI1, DBTYPE_I2, DBTYPE_I4, DBTYPE_I8
        pvGetFieldType = ucsFtInteger
    Case DBTYPE_R8, DBTYPE_CY
        pvGetFieldType = ucsFtDouble
    Case DBTYPE_BYTES
        pvGetFieldType = ucsFtBlob
    Case DBTYPE_VARIANT
        pvGetFieldType = ucsFtNull
    Case DBTYPE_DATE
        pvGetFieldType = ucsFtDate
    Case DBTYPE_BOOL
        pvGetFieldType = ucsFtBoolean
    Case DBTYPE_DBDATE
        pvGetFieldType = ucsFtShortDate
    Case DBTYPE_DBTIME
        pvGetFieldType = ucsFtTime
    Case Else
        pvGetFieldType = ucsFtText
    End Select
End Function

Private Function pvIsInArray(vArray As Variant, ByVal lValue As Long) As Boolean
    Dim vItem           As Variant

    For Each vItem In vArray
        If vItem = lValue Then
            pvIsInArray = True
            Exit Function
        End If
    Next
End Function

'--- name and type of a column of the columns rowset
Private Sub pvInitMetaColumn(uCol As UcsOsqColumn, ByVal lPropid As Long)
    Dim lType           As Long
    Dim sName           As String

    lType = DBTYPE_WSTR
    Select Case lPropid
    Case DBCOLUMN_IDNAME
        sName = "DBCOLUMN_IDNAME"
    Case DBCOLUMN_GUID
        sName = "DBCOLUMN_GUID"
        lType = DBTYPE_GUID
    Case DBCOLUMN_PROPID
        sName = "DBCOLUMN_PROPID"
        lType = DBTYPE_UI4
    Case DBCOLUMN_NAME
        sName = "DBCOLUMN_NAME"
    Case DBCOLUMN_NUMBER
        sName = "DBCOLUMN_NUMBER"
        lType = DBTYPE_UI4
    Case DBCOLUMN_TYPE
        sName = "DBCOLUMN_TYPE"
        lType = DBTYPE_UI2
    Case DBCOLUMN_TYPEINFO
        sName = "DBCOLUMN_TYPEINFO"
        lType = DBTYPE_IUNKNOWN
    Case DBCOLUMN_COLUMNSIZE
        sName = "DBCOLUMN_COLUMNSIZE"
        lType = DBTYPE_UI4
    Case DBCOLUMN_PRECISION
        sName = "DBCOLUMN_PRECISION"
        lType = DBTYPE_UI2
    Case DBCOLUMN_SCALE
        sName = "DBCOLUMN_SCALE"
        lType = DBTYPE_I2
    Case DBCOLUMN_FLAGS
        sName = "DBCOLUMN_FLAGS"
        lType = DBTYPE_UI4
    Case DBCOLUMN_BASECATALOGNAME
        sName = "DBCOLUMN_BASECATALOGNAME"
    Case DBCOLUMN_BASESCHEMANAME
        sName = "DBCOLUMN_BASESCHEMANAME"
    Case DBCOLUMN_BASETABLENAME
        sName = "DBCOLUMN_BASETABLENAME"
    Case DBCOLUMN_BASECOLUMNNAME
        sName = "DBCOLUMN_BASECOLUMNNAME"
    Case DBCOLUMN_KEYCOLUMN
        sName = "DBCOLUMN_KEYCOLUMN"
        lType = DBTYPE_BOOL
    Case DBCOLUMN_ISAUTOINCREMENT
        sName = "DBCOLUMN_ISAUTOINCREMENT"
        lType = DBTYPE_BOOL
    Case DBCOLUMN_DEFAULTVALUE
        sName = "DBCOLUMN_DEFAULTVALUE"
        lType = DBTYPE_VARIANT
    Case DBCOLUMN_ISUNIQUE
        sName = "DBCOLUMN_ISUNIQUE"
        lType = DBTYPE_BOOL
    Case LNG_ID_COLUMNTYPE
        sName = "ColumnType"
        lType = DBTYPE_I4
    Case LNG_ID_ORIGINALDATATYPE
        sName = "OriginalDataType"
    End Select
    InitMetaColumn uCol, sName, lType
    uCol.IdPropid = lPropid
End Sub

'--- value of a column of the columns rowset for column lIdx of this rowset
Private Function pvGetMetaValue(ByVal lPropid As Long, ByVal lIdx As Long) As Variant
    pvGetMetaValue = Null
    With m_aColumns(lIdx)
        Select Case lPropid
        Case DBCOLUMN_IDNAME, DBCOLUMN_NAME
            pvGetMetaValue = .Name
        Case DBCOLUMN_NUMBER
            pvGetMetaValue = lIdx + 1
        Case DBCOLUMN_TYPE
            pvGetMetaValue = .DbType
        Case DBCOLUMN_COLUMNSIZE
            pvGetMetaValue = CLng(.Size)
        Case DBCOLUMN_PRECISION
            pvGetMetaValue = CLng(.Precision)
        Case DBCOLUMN_SCALE
            pvGetMetaValue = CLng(.Scale)
        Case DBCOLUMN_FLAGS
            pvGetMetaValue = pvGetColumnFlags(m_aColumns(lIdx))
        Case DBCOLUMN_BASESCHEMANAME
            If LenB(.BaseSchema) <> 0 Then
                pvGetMetaValue = .BaseSchema
            End If
        Case DBCOLUMN_BASETABLENAME
            If LenB(.BaseTable) <> 0 Then
                pvGetMetaValue = .BaseTable
            End If
        Case DBCOLUMN_BASECOLUMNNAME
            If LenB(.BaseColumn) <> 0 Then
                pvGetMetaValue = .BaseColumn
            End If
        Case DBCOLUMN_KEYCOLUMN
            pvGetMetaValue = .IsKey
        Case DBCOLUMN_ISAUTOINCREMENT
            pvGetMetaValue = .IsAutoIncrement
        Case DBCOLUMN_DEFAULTVALUE
            If Not IsEmpty(.DefaultValue) Then
                pvGetMetaValue = .DefaultValue
            End If
        Case DBCOLUMN_ISUNIQUE
            pvGetMetaValue = .IsUnique
        Case LNG_ID_COLUMNTYPE
            pvGetMetaValue = CLng(pvGetFieldType(.DbType))
        Case LNG_ID_ORIGINALDATATYPE
            pvGetMetaValue = .DeclType
        End Select
    End With
End Function

'--- columns of a base table are writable through the rowset or, for the cursor engine, through commands,
'--- with RC6Compat every column is, so client-side recordsets can change expressions as RC6's do
Private Function pvGetColumnFlags(uCol As UcsOsqColumn) As Long
    pvGetColumnFlags = uCol.Flags
    If m_bUpdatable Then
        pvGetColumnFlags = pvGetColumnFlags Or DBCOLUMNFLAGS_WRITE
    ElseIf m_oSession.frDataSource.frRc6Compat Then
        pvGetColumnFlags = pvGetColumnFlags Or DBCOLUMNFLAGS_WRITEUNKNOWN
    ElseIf m_eMode = ucsRsmForward And LenB(uCol.BaseColumn) <> 0 Then
        pvGetColumnFlags = pvGetColumnFlags Or DBCOLUMNFLAGS_WRITEUNKNOWN
    End If
    If uCol.IsKey Then
        pvGetColumnFlags = pvGetColumnFlags Or DBCOLUMNFLAGS_KEYCOLUMN
    End If
End Function

Private Function pvSampleValueType(sColumn As String) As Long
    Const FUNC_NAME     As String = "pvSampleValueType"
    Dim hDb             As LongPtr
    Dim hStmt           As LongPtr

    On Error GoTo EH
    hDb = m_oSession.frDbHandle
    hStmt = SqlitePrepare(hDb, "SELECT " & QuoteIdentifier(sColumn) & " FROM " & m_sTableSql & " WHERE " & QuoteIdentifier(sColumn) & " IS NOT NULL LIMIT 1")
    If SqliteStep(hDb, hStmt) Then
        pvSampleValueType = stub_sqlite3_column_type(hStmt, 0)
    End If
    SqliteFinalize hStmt
    Exit Function
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Function

Private Sub pvLoadKeys(ByVal hDb As LongPtr)
    Const FUNC_NAME     As String = "pvLoadKeys"
    Dim hStmt           As LongPtr

    On Error GoTo EH
    hStmt = SqlitePrepare(hDb, "SELECT " & m_sRowid & " FROM " & m_sTableSql & " ORDER BY " & pvGetKeyOrder(Reverse:=False))
    ReDim m_aKeys(0 To 1023) As Currency
    m_lKeyCount = 0
    Do While SqliteStep(hDb, hStmt)
        If m_lKeyCount > UBound(m_aKeys) Then
            ReDim Preserve m_aKeys(0 To 2 * m_lKeyCount - 1) As Currency
        End If
        m_aKeys(m_lKeyCount) = stub_sqlite3_column_int64(hStmt, 0)
        m_lKeyCount = m_lKeyCount + 1
    Loop
    SqliteFinalize hStmt
    m_lKeysVersion = m_lKeysVersion + 1
    Exit Sub
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Sub

Private Sub pvInitBlocks()
    Dim lIdx            As Long

    m_lBlockCount = m_oSession.frDataSource.frCursorCacheRows \ LNG_BLOCK_SIZE
    If m_lBlockCount < 2 Then
        m_lBlockCount = 2
    End If
    ReDim m_aBlocks(0 To m_lBlockCount - 1) As UcsOsqBlock
    For lIdx = 0 To m_lBlockCount - 1
        m_aBlocks(lIdx).Number = -1
    Next
    '--- the columns consumers asked for lately are converted when the keyset is read again
    If m_lLoadSerial = 0 Then
        ReDim m_aColumnSeen(0 To m_lColumnCount) As Long
        ReDim m_aLoadColumns(0 To m_lColumnCount) As Long
        m_lLoadSerial = 1
    End If
    ReDim m_aColumnCache(0 To m_lColumnCount) As UcsOsqColumnCache
    m_lCachedColumns = 0
    m_lNarrowCost = 0
End Sub

'--- cache slot for keyset block lBlock, reuses the least recently used unpinned slot (values not loaded yet),
'--- a reused slot keeps its values array as only rows loaded again are read
Private Function pvGetBlock(ByVal lBlock As Long) As Long
    Dim lIdx            As Long
    Dim lOldest         As Long

    m_lStamp = m_lStamp + 1
    lOldest = -1
    For lIdx = 0 To m_lBlockCount - 1
        If m_aBlocks(lIdx).Number = lBlock Then
            m_aBlocks(lIdx).Stamp = m_lStamp
            pvGetBlock = lIdx
            Exit Function
        End If
        If m_aBlocks(lIdx).Pins = 0 Then
            If lOldest < 0 Then
                lOldest = lIdx
            ElseIf m_aBlocks(lIdx).Stamp < m_aBlocks(lOldest).Stamp Then
                lOldest = lIdx
            End If
        End If
    Next
    '--- every block holds rows of live row handles, grow the cache
    If lOldest < 0 Then
        lOldest = m_lBlockCount
        m_lBlockCount = m_lBlockCount + 1
        ReDim Preserve m_aBlocks(0 To m_lBlockCount - 1) As UcsOsqBlock
        m_aBlocks(lOldest).Number = -1
    End If
    With m_aBlocks(lOldest)
        If .Number < 0 Then
            ReDim .Values(0 To m_lColumnCount, 0 To LNG_BLOCK_SIZE - 1) As Variant
            ReDim .Converted(0 To m_lColumnCount, 0 To LNG_BLOCK_SIZE - 1) As Long
            ReDim .Serials(0 To LNG_BLOCK_SIZE - 1) As Long
        End If
        ReDim .State(0 To LNG_BLOCK_SIZE - 1) As Byte
        .Number = lBlock
        .Stamp = m_lStamp
    End With
    pvGetBlock = lOldest
End Function

'--- loads row lIdx of a cache block and the rows after it up to keyset position lLastPos in the same block, only
'--- the columns asked for lately are converted from the statement, a Reload adds to the columns of the last load
Private Sub pvLoadRows(ByVal lSlot As Long, ByVal lIdx As Long, ByVal lLastPos As Long, Optional ByVal Reload As Boolean)
    Const FUNC_NAME     As String = "pvLoadRows"
    Dim hDb             As LongPtr
    Dim lBase           As Long
    Dim lFirst          As Long
    Dim lLast           As Long
    Dim lKey            As Long
    Dim bAll            As Boolean
    Dim lSerial         As Long
    Dim cyRowid         As Currency
    Dim lSteps          As Long
    Dim lJdx            As Long
    Dim lCol            As Long

    On Error GoTo EH
    hDb = m_oSession.frDbHandle
    lBase = m_aBlocks(lSlot).Number * LNG_BLOCK_SIZE
    lFirst = lBase + lIdx
    lLast = lLastPos - 1
    '--- a changed rowid can break the key order, the range scan needs it ascending
    For lKey = lFirst + 1 To lLast
        If m_aBlocks(lSlot).State(lKey - lBase) <> ucsRwsNotLoaded Or m_aKeys(lKey) <= m_aKeys(lKey - 1) Or pvIsPendingNew(lKey + 1) Then
            lLast = lKey - 1
            Exit For
        End If
    Next
    For lKey = lFirst To lLast
        m_aBlocks(lSlot).State(lKey - lBase) = ucsRwsDeleted
    Next
    pvBuildLoadColumns Reload:=Reload
    '--- a row with every column converted has a negative serial and no Converted serials
    bAll = (m_lLoadColumnCount = m_lColumnCount)
    lSerial = IIf(bAll, -m_lLoadSerial, m_lLoadSerial)
    Call stub_sqlite3_bind_int64(m_hBlockStmt, 1, m_aKeys(lFirst))
    Call stub_sqlite3_bind_int64(m_hBlockStmt, 2, m_aKeys(lLast))
    lKey = lFirst
    '--- both the keys and the range scan are ordered by rowid, rows deleted since stay ucsRwsDeleted
    Do While SqliteStep(hDb, m_hBlockStmt)
        cyRowid = stub_sqlite3_column_int64(m_hBlockStmt, 0)
        lSteps = lSteps + 1
        Do While lKey <= lLast
            If m_aKeys(lKey) >= cyRowid Then
                Exit Do
            End If
            lKey = lKey + 1
        Loop
        If lKey > lLast Then
            Exit Do
        End If
        If m_aKeys(lKey) = cyRowid Then
            For lJdx = 0 To m_lLoadColumnCount - 1
                lCol = m_aLoadColumns(lJdx)
                m_aBlocks(lSlot).Values(lCol, lKey - lBase) = SqliteReadColumn(m_hBlockStmt, lCol + 1, m_aColumns(lCol).DbType, m_eValueFlags)
                If Not bAll Then
                    m_aBlocks(lSlot).Converted(lCol, lKey - lBase) = lSerial
                End If
            Next
            m_aBlocks(lSlot).Serials(lKey - lBase) = lSerial
            m_aBlocks(lSlot).State(lKey - lBase) = ucsRwsPresent
            lKey = lKey + 1
            '--- one more step would move the cursor past the range, to the next cell or page
            If lKey > lLast Then
                Exit Do
            End If
        End If
    Loop
    SqliteReset m_hBlockStmt
    m_lNextKey = lLast + 1
    '--- a few of many columns read on many rows cost less with a scan of the whole table for each
    If m_lLoadColumnCount <= LNG_NARROW_COLUMNS And 2 * m_lLoadColumnCount <= m_lColumnCount Then
        m_lNarrowCost = m_lNarrowCost + lSteps + LNG_SEEK_STEPS
        If m_lNarrowCost >= m_lKeyCount \ LNG_COLUMN_SCAN_RATIO Then
            pvCacheLoadColumns
        End If
    Else
        m_lNarrowCost = 0
    End If
    Exit Sub
EH:
    SqliteReset m_hBlockStmt
    RaiseError FUNC_NAME
End Sub

'--- pins the cache block of a keyset row and loads its values with the columns of Accessor among them, False when
'--- the row was deleted
Private Function pvLoadKeysetRow(ByVal hRow As LongPtr, Optional ByVal Accessor As LongPtr, Optional ByVal Reload As Boolean) As Boolean
    Dim lPos            As Long
    Dim lSlot           As Long
    Dim lIdx            As Long

    lPos = m_aRows(hRow - 1).Position
    If lPos < 1 Or pvIsDeletedPos(lPos) Then
        Exit Function
    End If
    lSlot = m_aRows(hRow - 1).BlockSlot
    lIdx = (lPos - 1) Mod LNG_BLOCK_SIZE
    If lSlot < 0 Then
        lSlot = pvGetBlock((lPos - 1) \ LNG_BLOCK_SIZE)
        m_aBlocks(lSlot).Pins = m_aBlocks(lSlot).Pins + 1
        m_aRows(hRow - 1).BlockSlot = lSlot
        m_aRows(hRow - 1).BlockIndex = lIdx
    End If
    If m_aBlocks(lSlot).State(lIdx) = ucsRwsNotLoaded Then
        If Accessor <> 0 Then
            pvMarkAccessorColumns Accessor
        End If
        pvLoadRows lSlot, lIdx, pvGetReadAheadPos(hRow), Reload:=Reload
    End If
    pvLoadKeysetRow = (m_aBlocks(lSlot).State(lIdx) = ucsRwsPresent)
End Function

'--- loads a cached keyset row again with the columns of accessor hAccessor converted, the rows after it in its
'--- block lack them too and are read again with it, False when the row was deleted
Private Function pvReloadKeysetRow(ByVal hRow As LongPtr, ByVal hAccessor As LongPtr) As Boolean
    Dim lSlot           As Long
    Dim lIdx            As Long

    lSlot = m_aRows(hRow - 1).BlockSlot
    For lIdx = m_aRows(hRow - 1).BlockIndex To LNG_BLOCK_SIZE - 1
        If m_aBlocks(lSlot).State(lIdx) = ucsRwsPresent Then
            m_aBlocks(lSlot).State(lIdx) = ucsRwsNotLoaded
        End If
    Next
    pvReloadKeysetRow = pvLoadKeysetRow(hRow, Accessor:=hAccessor, Reload:=True)
End Function

'--- the columns bound by accessor hAccessor count as asked for since the last load
Private Sub pvMarkAccessorColumns(ByVal hAccessor As LongPtr)
    Dim lIdx            As Long
    Dim uBinding        As DBBINDING

    For lIdx = 0 To m_oAccessors.frBindingCount(hAccessor) - 1
        m_oAccessors.frGetBinding hAccessor, lIdx, uBinding
        If uBinding.iOrdinal > 0 Then
            m_aColumnSeen(uBinding.iOrdinal - 1) = m_lLoadSerial
        End If
    Next
End Sub

'--- starts a load that converts the columns asked for since the load before the last one, a column read on no
'--- row of two loads drops out, a Reload keeps the serial of the last load so its columns only grow
Private Sub pvBuildLoadColumns(Optional ByVal Reload As Boolean)
    Dim lSince          As Long
    Dim lCol            As Long

    '--- the columns of the last load were asked for since the serial before it
    lSince = m_lLoadSerial - 1
    If Reload Then
        lSince = lSince - 1
    End If
    m_lLoadColumnCount = 0
    For lCol = 0 To m_lColumnCount - 1
        If m_aColumnSeen(lCol) > 0 And m_aColumnSeen(lCol) >= lSince Then
            m_aLoadColumns(m_lLoadColumnCount) = lCol
            m_lLoadColumnCount = m_lLoadColumnCount + 1
        End If
    Next
    If Not Reload Then
        m_lLoadSerial = m_lLoadSerial + 1
    End If
End Sub

'--- caches the whole columns of the last load by keyset position, the loads spent on these columns alone would
'--- have paid for the scans
Private Sub pvCacheLoadColumns()
    Dim lJdx            As Long
    Dim lCol            As Long

    m_lNarrowCost = 0
    If Not m_bCacheColumns Or m_lIndexColumnCount <> 0 Or m_lKeyCount = 0 Or m_lKeyCount > LNG_COLUMN_CACHE_ROWS Then
        Exit Sub
    End If
    For lJdx = 0 To m_lLoadColumnCount - 1
        lCol = m_aLoadColumns(lJdx)
        If m_aColumnCache(lCol).Count = 0 And m_lCachedColumns < LNG_NARROW_COLUMNS Then
            pvCacheColumn lCol
        End If
    Next
End Sub

'--- reads column lCol of every keyset row with one scan in rowid order, rows whose rowid changed stay uncached
Private Sub pvCacheColumn(ByVal lCol As Long)
    Const FUNC_NAME     As String = "pvCacheColumn"
    Dim hDb             As LongPtr
    Dim hStmt           As LongPtr
    Dim lKey            As Long
    Dim cyRowid         As Currency

    On Error GoTo EH
    hDb = m_oSession.frDbHandle
    hStmt = SqlitePrepare(hDb, "SELECT " & m_sRowid & ", " & QuoteIdentifier(m_aColumns(lCol).Name) & " FROM " & m_sTableSql & " ORDER BY " & m_sRowid)
    ReDim m_aColumnCache(lCol).Values(0 To m_lKeyCount - 1) As Variant
    Do While SqliteStep(hDb, hStmt)
        cyRowid = stub_sqlite3_column_int64(hStmt, 0)
        Do While lKey < m_lKeyCount
            If m_aKeys(lKey) >= cyRowid Then
                Exit Do
            End If
            lKey = lKey + 1
        Loop
        If lKey >= m_lKeyCount Then
            Exit Do
        End If
        If m_aKeys(lKey) = cyRowid Then
            m_aColumnCache(lCol).Values(lKey) = SqliteReadColumn(hStmt, 1, m_aColumns(lCol).DbType, m_eValueFlags)
            lKey = lKey + 1
        End If
    Loop
    SqliteFinalize hStmt
    m_aColumnCache(lCol).Count = m_lKeyCount
    m_lCachedColumns = m_lCachedColumns + 1
    Exit Sub
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Sub

'--- the row at keyset position lPos reads its values from the table again
Private Sub pvForgetCachedValues(ByVal lPos As Long)
    Dim lCol            As Long

    If m_lCachedColumns = 0 Then
        Exit Sub
    End If
    For lCol = 0 To m_lColumnCount - 1
        If lPos <= m_aColumnCache(lCol).Count Then
            m_aColumnCache(lCol).Values(lPos - 1) = Empty
        End If
    Next
End Sub

'--- last keyset position to load with a row: the rest of its block when the keyset is read in order, in a chapter
'--- read in view order the positions of the next ranks while they ascend in the block and fill at least half of it
Private Function pvGetReadAheadPos(ByVal hRow As LongPtr) As Long
    Dim lPos            As Long
    Dim lChap           As Long
    Dim lRank           As Long
    Dim lEnd            As Long
    Dim lCount          As Long
    Dim lNext           As Long

    With m_aRows(hRow - 1)
        lPos = .Position
        lChap = .Chapter
        lRank = .Rank
    End With
    pvGetReadAheadPos = lPos
    '--- in index order rowids far apart would make the range scan read most of the table
    If m_lIndexColumnCount <> 0 Then
        Exit Function
    End If
    lEnd = ((lPos - 1) \ LNG_BLOCK_SIZE + 1) * LNG_BLOCK_SIZE
    If lEnd > m_lKeyCount Then
        lEnd = m_lKeyCount
    End If
    If lChap < 0 Or lChap >= m_lChapterSlots Then
        If lPos - 1 = m_lNextKey Then
            pvGetReadAheadPos = lEnd
        End If
        Exit Function
    End If
    With m_aChapters(lChap)
        '--- the rank is from the fetch, a chapter changed or reused since does not match the position
        If .RefCount <= 0 Or lRank < 1 Or lRank > .Count Then
            Exit Function
        End If
        If .Positions(lRank) <> lPos Then
            Exit Function
        End If
        '--- rows read ahead of random seeks are evicted before they are read, a seek away from the rank before loads its row only
        If lRank > 1 Then
            If Not pvIsCachedPos(.Positions(lRank - 1)) Then
                Exit Function
            End If
        End If
        lCount = 1
        Do While lRank + lCount <= .Count
            lNext = .Positions(lRank + lCount)
            If lNext <= pvGetReadAheadPos Or lNext > lEnd Then
                Exit Do
            End If
            '--- a row of the range outside the chapter costs a step like one in it
            If lNext - lPos + 1 > 2 * (lCount + 1) Then
                Exit Do
            End If
            pvGetReadAheadPos = lNext
            lCount = lCount + 1
        Loop
    End With
End Function

'--- the row at keyset position lPos is in a cache block
Private Function pvIsCachedPos(ByVal lPos As Long) As Boolean
    Dim lBlock          As Long
    Dim lIdx            As Long

    lBlock = (lPos - 1) \ LNG_BLOCK_SIZE
    For lIdx = 0 To m_lBlockCount - 1
        If m_aBlocks(lIdx).Number = lBlock Then
            pvIsCachedPos = (m_aBlocks(lIdx).State((lPos - 1) Mod LNG_BLOCK_SIZE) <> ucsRwsNotLoaded)
            Exit Function
        End If
    Next
End Function

'--- new row handle for keyset position lPos (1-based), values are loaded on the first GetData, the chapter
'--- rank the row was fetched at drives the read-ahead
Private Function pvGetKeysetRow(ByVal lPos As Long, Optional ByVal Chapter As Long = -1, Optional ByVal Rank As Long) As LongPtr
    pvGetKeysetRow = pvAllocRow(lPos, DBROWSTATUS_S_OK)
    With m_aRows(pvGetKeysetRow - 1)
        .Chapter = Chapter
        .Rank = Rank
    End With
End Function

'--- fetches lCount rows starting at rank lStart of chapter lChap (-1 for all rows), backwards when lCount < 0
Private Function pvFetchKeyset(ByVal lChap As Long, ByVal lStart As Long, ByVal lCount As Long, ByVal lObtainedPtr As LongPtr, ByVal lRowsPtr As LongPtr) As Long
    Dim lStep           As Long
    Dim lWanted         As Long
    Dim lRows           As Long
    Dim lAvailable      As Long
    Dim lObtained       As Long
    Dim lArrayPtr       As LongPtr
    Dim lPos            As Long
    Dim lIdx            As Long

    lStep = IIf(lCount < 0, -1, 1)
    lWanted = Abs(lCount)
    lRows = pvGetRowCount(lChap)
    If lStart >= 1 And lStart <= lRows Then
        lAvailable = IIf(lStep > 0, lRows - lStart + 1, lStart)
    End If
    lObtained = IIf(lWanted < lAvailable, lWanted, lAvailable)
    If lObtained = 0 Then
        pvFetchKeyset = DB_S_ENDOFROWSET
        Exit Function
    End If
    lArrayPtr = PeekPtr(lRowsPtr)
    If lArrayPtr = NULL_PTR Then
        lArrayPtr = AllocMem(lObtained * PTR_SIZE)
        Call PokePtr(lRowsPtr, lArrayPtr)
    End If
    lPos = pvGetRankPos(lChap, lStart)
    For lIdx = 0 To lObtained - 1
        If lIdx > 0 Then
            If lChap >= 0 Then
                lPos = m_aChapters(lChap).Positions(lStart + lIdx * lStep)
            Else
                lPos = lPos + lStep
                Do While pvIsDeletedPos(lPos)
                    lPos = lPos + lStep
                Loop
            End If
        End If
        Call PokePtr(lArrayPtr + lIdx * PTR_SIZE, pvGetKeysetRow(lPos, Chapter:=lChap, Rank:=lStart + lIdx * lStep))
        Call PokePtr(lObtainedPtr, lIdx + 1)
    Next
    If lObtained < lWanted Then
        pvFetchKeyset = DB_S_ENDOFROWSET
    End If
End Function

'--- rows of chapter lChap, for -1 rows of the keyset not deleted through this rowset
'--- rank of the first row from lRank on in direction lStep that matches sExpr, 0 when there is none
Private Function pvFindRank(ByVal lChap As Long, ByVal lRank As Long, ByVal lStep As Long, sExpr As String, aParams() As Variant, ByVal lParamCount As Long) As Long
    Const FUNC_NAME     As String = "pvFindRank"
    Dim lRows           As Long
    Dim lPos            As Long
    Dim bSeek           As Boolean
    Dim sSql            As String
    Dim hDb             As LongPtr
    Dim hStmt           As LongPtr
    Dim lIdx            As Long
    Dim lResult         As Long
    Dim aMatches()      As Currency
    Dim lMatchCount     As Long

    On Error GoTo EH
    lRows = pvGetRowCount(lChap)
    If lRank < 1 Or lRank > lRows Then
        Exit Function
    End If
    lPos = pvGetRankPos(lChap, lRank)
    '--- keys loaded in rowid order and not reordered by an index, an insert or a changed rowid
    If lChap < 0 Then
        If m_lKeyIndexVersion <> m_lKeysVersion Then
            pvBuildKeyIndex
        End If
        bSeek = m_bKeysAscending
    End If
    sSql = "SELECT " & m_sRowid & " FROM " & m_sTableSql & " WHERE (" & sExpr & ")"
    If bSeek Then
        sSql = sSql & " AND " & m_sRowid & IIf(lStep > 0, " >= ?", " <= ?") & lParamCount + 1 & " ORDER BY " & m_sRowid & IIf(lStep > 0, vbNullString, " DESC")
    Else
        sSql = sSql & " ORDER BY " & m_sRowid
    End If
    If TraceEnabled() Then
        TraceLog "    find " & sSql
    End If
    hDb = m_oSession.frDbHandle
    hStmt = SqlitePrepare(hDb, sSql)
    For lIdx = 0 To lParamCount - 1
        lResult = SqliteBindVariant(hStmt, lIdx + 1, aParams(lIdx))
        If lResult <> SQLITE_OK Then
            SqliteFinalize hStmt
            On Error GoTo 0
            Err.Raise SqliteGetHResult(lResult), , SqliteGetError(hDb, lResult)
        End If
    Next
    If bSeek Then
        '--- rows of other connections are not in the keyset and own deleted rows are skipped
        Call stub_sqlite3_bind_int64(hStmt, lParamCount + 1, m_aKeys(lPos - 1))
        Do While SqliteStep(hDb, hStmt)
            lPos = pvFindKeyPos(stub_sqlite3_column_int64(hStmt, 0))
            If lPos > 0 Then
                If Not pvIsDeletedPos(lPos) Then
                    pvFindRank = lPos - pvCountDeletedBefore(lPos)
                    Exit Do
                End If
            End If
        Loop
    Else
        ReDim aMatches(0 To 1023) As Currency
        Do While SqliteStep(hDb, hStmt)
            If lMatchCount > UBound(aMatches) Then
                ReDim Preserve aMatches(0 To 2 * lMatchCount - 1) As Currency
            End If
            aMatches(lMatchCount) = stub_sqlite3_column_int64(hStmt, 0)
            lMatchCount = lMatchCount + 1
        Loop
        If lMatchCount > 0 Then
            Do While lRank >= 1 And lRank <= lRows
                lPos = pvGetRankPos(lChap, lRank)
                If pvHasKey(aMatches, lMatchCount, m_aKeys(lPos - 1)) Then
                    pvFindRank = lRank
                    Exit Do
                End If
                lRank = lRank + lStep
            Loop
        End If
    End If
    SqliteFinalize hStmt
    Exit Function
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Function


Private Function pvHasKey(aKeys() As Currency, ByVal lCount As Long, ByVal cyKey As Currency) As Boolean
    Dim lLow            As Long
    Dim lHigh           As Long
    Dim lMid            As Long

    lHigh = lCount - 1
    Do While lLow <= lHigh
        lMid = (lLow + lHigh) \ 2
        If aKeys(lMid) < cyKey Then
            lLow = lMid + 1
        ElseIf aKeys(lMid) > cyKey Then
            lHigh = lMid - 1
        Else
            pvHasKey = True
            Exit Function
        End If
    Loop
End Function

'--- the next fetch position after lObtained rows fetched from rank lFound in the direction of lCount, as GetNextRows leaves it
Private Sub pvSetFetchRank(ByVal lChap As Long, ByVal lFound As Long, ByVal lCount As Long, ByVal lObtained As Long, ByVal lRowsPtr As LongPtr)
    Dim hRow            As LongPtr

    If lChap >= 0 Then
        If lObtained = 0 Then
            m_aChapters(lChap).FetchRank = IIf(lCount > 0, m_aChapters(lChap).Count, 0)
        ElseIf lCount > 0 Then
            m_aChapters(lChap).FetchRank = lFound - 1 + lObtained
        Else
            m_aChapters(lChap).FetchRank = lFound - lObtained
        End If
    ElseIf lObtained > 0 Then
        hRow = PeekPtr(PeekPtr(lRowsPtr) + (lObtained - 1) * PTR_SIZE)
        m_lFetchPos = m_aRows(hRow - 1).Position + IIf(lCount > 0, 0, -1)
    ElseIf lCount > 0 Then
        m_lFetchPos = m_lKeyCount
    Else
        m_lFetchPos = 0
    End If
End Sub

Private Function pvGetRowCount(ByVal lChap As Long) As Long
    If lChap >= 0 Then
        pvGetRowCount = m_aChapters(lChap).Count
    Else
        pvGetRowCount = m_lKeyCount - m_lDeletedCount
    End If
End Function

'--- number of own deleted rows at keyset positions below lPos
Private Function pvCountDeletedBefore(ByVal lPos As Long) As Long
    Dim lLow            As Long
    Dim lHigh           As Long
    Dim lMid            As Long

    lHigh = m_lDeletedCount
    Do While lLow < lHigh
        lMid = (lLow + lHigh) \ 2
        If m_aDeleted(lMid) < lPos Then
            lLow = lMid + 1
        Else
            lHigh = lMid
        End If
    Loop
    pvCountDeletedBefore = lLow
End Function

Private Function pvIsDeletedPos(ByVal lPos As Long) As Boolean
    Dim lIdx            As Long

    If m_lDeletedCount = 0 Then
        Exit Function
    End If
    lIdx = pvCountDeletedBefore(lPos)
    If lIdx < m_lDeletedCount Then
        pvIsDeletedPos = (m_aDeleted(lIdx) = lPos)
    End If
End Function

Private Sub pvMarkDeleted(ByVal lPos As Long)
    Dim lIdx            As Long
    Dim lJdx            As Long

    lIdx = pvCountDeletedBefore(lPos)
    If m_lDeletedCount > UBound(m_aDeleted) Then
        ReDim Preserve m_aDeleted(0 To 2 * m_lDeletedCount - 1) As Long
    End If
    For lJdx = m_lDeletedCount To lIdx + 1 Step -1
        m_aDeleted(lJdx) = m_aDeleted(lJdx - 1)
    Next
    m_aDeleted(lIdx) = lPos
    m_lDeletedCount = m_lDeletedCount + 1
    pvRemoveFromChapters lPos
    pvForgetCachedValues lPos
End Sub

'--- keyset position of the row with rank lRank (1-based among rows not deleted) in chapter lChap, 0 when out of range
Private Function pvGetRankPos(ByVal lChap As Long, ByVal lRank As Long) As Long
    Dim lIdx            As Long

    If lRank < 1 Or lRank > pvGetRowCount(lChap) Then
        Exit Function
    End If
    If lChap >= 0 Then
        pvGetRankPos = m_aChapters(lChap).Positions(lRank)
        Exit Function
    End If
    pvGetRankPos = lRank
    For lIdx = 0 To m_lDeletedCount - 1
        If m_aDeleted(lIdx) > pvGetRankPos Then
            Exit For
        End If
        pvGetRankPos = pvGetRankPos + 1
    Next
End Function

'--- rank in chapter lChap of the row lOffset rows away from a bookmark, a deleted row sits between its neighbours
Private Function pvGetBookmarkRank(ByVal lChap As Long, ByVal lSize As LongPtr, ByVal lBookmarkPtr As LongPtr, ByVal lOffset As Long, lRank As Long) As Long
    Dim lPos            As Long
    Dim lChapRank       As Long

    pvGetBookmarkRank = pvGetBookmarkPos(lSize, lBookmarkPtr, lPos)
    If pvGetBookmarkRank < 0 Then
        Exit Function
    End If
    If lSize = 1 Then
        If PeekByte(lBookmarkPtr) = DBBMK_FIRST Then
            lRank = 1 + lOffset
        Else
            lRank = pvGetRowCount(lChap) + lOffset
        End If
    ElseIf lChap >= 0 Then
        '--- a row deleted from the chapter keeps minus the rank of the row after it
        lChapRank = pvGetChapterRank(lChap, lPos)
        If lChapRank > 0 Then
            lRank = lChapRank + lOffset
        ElseIf lChapRank < 0 Then
            lRank = -lChapRank - 1 + lOffset
            If lOffset <= 0 Then
                lRank = lRank + 1
            End If
        Else
            pvGetBookmarkRank = DB_E_BADBOOKMARK
        End If
    ElseIf pvIsDeletedPos(lPos) Then
        lRank = lPos - 1 - pvCountDeletedBefore(lPos) + lOffset
        If lOffset <= 0 Then
            lRank = lRank + 1
        End If
    Else
        lRank = lPos - pvCountDeletedBefore(lPos) + lOffset
    End If
End Function

'--- reads the row at keyset position lPos straight from the table, False when it is gone
Private Function pvReadTableRow(ByVal lPos As Long, aValues() As Variant) As Boolean
    Const FUNC_NAME     As String = "pvReadTableRow"
    Dim lCol            As Long

    On Error GoTo EH
    Call stub_sqlite3_bind_int64(m_hBlockStmt, 1, m_aKeys(lPos - 1))
    Call stub_sqlite3_bind_int64(m_hBlockStmt, 2, m_aKeys(lPos - 1))
    If SqliteStep(m_oSession.frDbHandle, m_hBlockStmt) Then
        ReDim aValues(0 To m_lColumnCount - 1) As Variant
        For lCol = 0 To m_lColumnCount - 1
            aValues(lCol) = SqliteReadColumn(m_hBlockStmt, lCol + 1, m_aColumns(lCol).DbType, m_eValueFlags)
        Next
        pvReadTableRow = True
    End If
    SqliteReset m_hBlockStmt
    Exit Function
EH:
    SqliteReset m_hBlockStmt
    RaiseError FUNC_NAME
End Function

'--- drops the pending changes and cached values of a row and reads it again, returns the DBROWSTATUS
Private Function pvResynchRow(ByVal hRow As LongPtr) As Long
    Dim lPos            As Long
    Dim lPend           As Long

    If Not pvIsValidRow(hRow) Then
        pvResynchRow = DBROWSTATUS_E_INVALID
        Exit Function
    End If
    lPos = m_aRows(hRow - 1).Position
    If pvIsPendingNew(lPos) Then
        pvResynchRow = DBROWSTATUS_E_NEWLYINSERTED
        Exit Function
    End If
    lPend = pvFindPending(lPos)
    If lPend >= 0 Then
        pvDiscardPending lPend
    End If
    pvInvalidateRow lPos
    If Not pvLoadKeysetRow(hRow) Then
        pvResynchRow = DBROWSTATUS_E_DELETED
    End If
End Function

'--- handles of all rows the consumer holds, returns their count
Private Function pvGetLiveRows(aRows() As LongPtr) As Long
    Dim lIdx            As Long

    ReDim aRows(0 To m_lRowSlots) As LongPtr
    For lIdx = 0 To m_lRowSlots - 1
        If m_aRows(lIdx).RefCount > 0 Then
            aRows(pvGetLiveRows) = lIdx + 1
            pvGetLiveRows = pvGetLiveRows + 1
        End If
    Next
End Function

'--- forgets the cached values of the row at lPos, the next GetData reads it again
Private Sub pvInvalidateRow(ByVal lPos As Long)
    Dim lBlock          As Long
    Dim lIdx            As Long

    pvForgetCachedValues lPos
    lBlock = (lPos - 1) \ LNG_BLOCK_SIZE
    For lIdx = 0 To m_lBlockCount - 1
        If m_aBlocks(lIdx).Number = lBlock Then
            m_aBlocks(lIdx).State((lPos - 1) Mod LNG_BLOCK_SIZE) = ucsRwsNotLoaded
            Exit For
        End If
    Next
End Sub

'--- key columns of index sIndex on the table, "PRIMARY KEY" is the rowid or the primary key, an empty name drops the index
Private Function pvLoadIndex(sIndex As String) As Boolean
    Const FUNC_NAME     As String = "pvLoadIndex"
    Dim sTable          As String
    Dim sSchema         As String
    Dim sSql            As String
    Dim hDb             As LongPtr
    Dim hStmt           As LongPtr
    Dim aColumns()      As UcsOsqIndexColumn
    Dim lCount          As Long
    Dim bExpression     As Boolean

    On Error GoTo EH
    If LenB(sIndex) = 0 Then
        m_sIndexName = vbNullString
        m_lIndexColumnCount = 0
        pvLoadIndex = True
        Exit Function
    End If
    sTable = QuoteString(m_aColumns(0).BaseTable)
    sSchema = QuoteString(m_aColumns(0).BaseSchema)
    If StrComp(sIndex, STR_PRIMARY_KEY_INDEX, vbTextCompare) = 0 Then
        sSql = "SELECT name, NULL, 0 FROM pragma_table_info(" & sTable & ", " & sSchema & ") WHERE pk > 0 ORDER BY pk"
    Else
        sSql = "SELECT x.name, x.coll, x.""desc"" FROM pragma_index_list(" & sTable & ", " & sSchema & ") AS il JOIN pragma_index_xinfo(il.name, " & sSchema & ") AS x " & _
            "WHERE il.name = " & QuoteString(sIndex) & " COLLATE NOCASE AND x.key = 1 ORDER BY x.seqno"
    End If
    hDb = m_oSession.frDbHandle
    hStmt = SqlitePrepare(hDb, sSql)
    ReDim aColumns(0 To 3) As UcsOsqIndexColumn
    Do While SqliteStep(hDb, hStmt)
        If lCount > UBound(aColumns) Then
            ReDim Preserve aColumns(0 To 2 * lCount - 1) As UcsOsqIndexColumn
        End If
        With aColumns(lCount)
            .Name = SqliteColumnText(hStmt, 0)
            .Collation = SqliteColumnText(hStmt, 1)
            .Descending = (stub_sqlite3_column_int(hStmt, 2) <> 0)
            bExpression = bExpression Or LenB(.Name) = 0
        End With
        lCount = lCount + 1
    Loop
    SqliteFinalize hStmt
    '--- keys of expressions cannot be bound to columns
    If lCount = 0 Or bExpression Then
        Exit Function
    End If
    m_sIndexName = sIndex
    m_aIndexColumns = aColumns
    m_lIndexColumnCount = lCount
    pvLoadIndex = True
    Exit Function
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Function

'--- ORDER BY list of the keyset: the current index columns, then rowid
Private Function pvGetKeyOrder(ByVal Reverse As Boolean) As String
    Dim lIdx            As Long

    For lIdx = 0 To m_lIndexColumnCount - 1
        pvGetKeyOrder = pvGetKeyOrder & pvGetIndexExpr(lIdx) & IIf(m_aIndexColumns(lIdx).Descending Xor Reverse, " DESC, ", ", ")
    Next
    pvGetKeyOrder = pvGetKeyOrder & m_sRowid & IIf(Reverse, " DESC", vbNullString)
End Function

Private Function pvGetIndexExpr(ByVal lIdx As Long) As String
    With m_aIndexColumns(lIdx)
        pvGetIndexExpr = QuoteIdentifier(.Name)
        If LenB(.Collation) <> 0 Then
            pvGetIndexExpr = pvGetIndexExpr & " COLLATE " & QuoteIdentifier(.Collation)
        End If
    End With
End Function

'--- position of a key column of the current index bound at rowset column lOrdinal, -1 for other columns
Private Function pvGetKeyIndex(ByVal lOrdinal As Long) As Long
    Dim lIdx            As Long

    pvGetKeyIndex = -1
    If lOrdinal < 1 Or lOrdinal > m_lColumnCount Then
        Exit Function
    End If
    For lIdx = 0 To m_lIndexColumnCount - 1
        If StrComp(m_aIndexColumns(lIdx).Name, m_aColumns(lOrdinal - 1).Name, vbTextCompare) = 0 Then
            pvGetKeyIndex = lIdx
            Exit Function
        End If
    Next
End Function

'--- keyset position of the first row in seek direction past or at the key values, 0 when there is none
Private Function pvSeekPosition(aKeys() As Variant, ByVal lKeyCount As Long, ByVal lOptions As Long) As Long
    Const FUNC_NAME     As String = "pvSeekPosition"
    Dim bReverse        As Boolean
    Dim lIdx            As Long
    Dim sWhere          As String
    Dim hDb             As LongPtr
    Dim hStmt           As LongPtr

    On Error GoTo EH
    bReverse = (lOptions = DBSEEK_LASTEQ Or lOptions = DBSEEK_BEFOREEQ Or lOptions = DBSEEK_BEFORE)
    If lOptions = DBSEEK_FIRSTEQ Or lOptions = DBSEEK_LASTEQ Then
        For lIdx = 0 To lKeyCount - 1
            sWhere = sWhere & IIf(lIdx > 0, " AND ", vbNullString) & pvGetIndexExpr(lIdx) & " IS ?" & lIdx + 1
        Next
    Else
        '--- lexicographic on the key prefix, equal prefixes pass only for the EQ variants
        sWhere = IIf(lOptions = DBSEEK_AFTEREQ Or lOptions = DBSEEK_BEFOREEQ, "1", "0")
        For lIdx = lKeyCount - 1 To 0 Step -1
            sWhere = "(" & pvGetIndexExpr(lIdx) & IIf(m_aIndexColumns(lIdx).Descending Xor bReverse, " < ?", " > ?") & lIdx + 1 & _
                " OR " & pvGetIndexExpr(lIdx) & " IS ?" & lIdx + 1 & " AND " & sWhere & ")"
        Next
    End If
    hDb = m_oSession.frDbHandle
    hStmt = SqlitePrepare(hDb, "SELECT " & m_sRowid & " FROM " & m_sTableSql & " WHERE " & sWhere & " ORDER BY " & pvGetKeyOrder(bReverse) & " LIMIT 1")
    For lIdx = 0 To lKeyCount - 1
        SqliteBindVariant hStmt, lIdx + 1, aKeys(lIdx)
    Next
    If SqliteStep(hDb, hStmt) Then
        pvSeekPosition = pvFindKeyPos(stub_sqlite3_column_int64(hStmt, 0))
    End If
    SqliteFinalize hStmt
    Exit Function
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Function

'--- 1-based keyset position of a rowid, 0 when the row is not in the keyset
Private Function pvFindKeyPos(ByVal cyRowid As Currency) As Long
    Dim lLow            As Long
    Dim lHigh           As Long
    Dim lMid            As Long
    Dim lKey            As Long

    If m_lKeyIndexVersion <> m_lKeysVersion Then
        pvBuildKeyIndex
    End If
    '--- binary search on the keys, through the index when they are not ascending
    lHigh = m_lKeyCount - 1
    Do While lLow <= lHigh
        lMid = (lLow + lHigh) \ 2
        If m_bKeysAscending Then
            lKey = lMid
        Else
            lKey = m_aKeyIndex(lMid)
        End If
        If m_aKeys(lKey) < cyRowid Then
            lLow = lMid + 1
        ElseIf m_aKeys(lKey) > cyRowid Then
            lHigh = lMid - 1
        Else
            pvFindKeyPos = lKey + 1
            Exit Function
        End If
    Loop
End Function

'--- key indexes ordered by rowid, not needed while the keys are ascending
Private Sub pvBuildKeyIndex()
    Dim lIdx            As Long
    Dim lTemp           As Long

    m_lKeyIndexVersion = m_lKeysVersion
    m_bKeysAscending = True
    For lIdx = 1 To m_lKeyCount - 1
        If m_aKeys(lIdx) <= m_aKeys(lIdx - 1) Then
            m_bKeysAscending = False
            Exit For
        End If
    Next
    If m_bKeysAscending Then
        Erase m_aKeyIndex
        Exit Sub
    End If
    '--- heapsort
    ReDim m_aKeyIndex(0 To m_lKeyCount - 1) As Long
    For lIdx = 0 To m_lKeyCount - 1
        m_aKeyIndex(lIdx) = lIdx
    Next
    For lIdx = m_lKeyCount \ 2 - 1 To 0 Step -1
        pvSiftKeyIndex lIdx, m_lKeyCount
    Next
    For lIdx = m_lKeyCount - 1 To 1 Step -1
        lTemp = m_aKeyIndex(0)
        m_aKeyIndex(0) = m_aKeyIndex(lIdx)
        m_aKeyIndex(lIdx) = lTemp
        pvSiftKeyIndex 0, lIdx
    Next
End Sub

Private Sub pvSiftKeyIndex(ByVal lRoot As Long, ByVal lEnd As Long)
    Dim lChild          As Long
    Dim lTemp           As Long

    Do
        lChild = 2 * lRoot + 1
        If lChild >= lEnd Then
            Exit Do
        End If
        If lChild + 1 < lEnd Then
            If m_aKeys(m_aKeyIndex(lChild + 1)) > m_aKeys(m_aKeyIndex(lChild)) Then
                lChild = lChild + 1
            End If
        End If
        If m_aKeys(m_aKeyIndex(lRoot)) >= m_aKeys(m_aKeyIndex(lChild)) Then
            Exit Do
        End If
        lTemp = m_aKeyIndex(lRoot)
        m_aKeyIndex(lRoot) = m_aKeyIndex(lChild)
        m_aKeyIndex(lChild) = lTemp
        lRoot = lChild
    Loop
End Sub

'--- index of an open chapter, -1 for DB_NULL_HCHAPTER
Private Function pvGetChapterIndex(ByVal hChapter As LongPtr, lChap As Long) As Long
    lChap = -1
    If hChapter = DB_NULL_HCHAPTER Then
        Exit Function
    End If
    If hChapter < 1 Or hChapter > m_lChapterSlots Then
        pvGetChapterIndex = DB_E_BADCHAPTER
        Exit Function
    End If
    If m_aChapters(hChapter - 1).RefCount <= 0 Then
        pvGetChapterIndex = DB_E_BADCHAPTER
        Exit Function
    End If
    lChap = hChapter - 1
End Function

Private Function pvAllocChapter() As Long
    Dim lIdx            As Long

    For lIdx = 0 To m_lChapterSlots - 1
        If m_aChapters(lIdx).RefCount = 0 Then
            Exit For
        End If
    Next
    If lIdx = m_lChapterSlots Then
        If m_lChapterSlots > UBound(m_aChapters) Then
            ReDim Preserve m_aChapters(0 To 2 * m_lChapterSlots - 1) As UcsOsqChapter
        End If
        m_lChapterSlots = m_lChapterSlots + 1
    End If
    m_aChapters(lIdx).RefCount = 1
    pvAllocChapter = lIdx
End Function

'--- rank of the row at keyset position lPos in chapter lChap, 0 when not in it, negative for a row deleted from it
Private Function pvGetChapterRank(ByVal lChap As Long, ByVal lPos As Long) As Long
    With m_aChapters(lChap)
        If lPos >= 1 And lPos <= UBound(.Ranks) Then
            pvGetChapterRank = .Ranks(lPos)
        End If
    End With
End Function

Private Sub pvAppendToChapter(ByVal lChap As Long, ByVal lPos As Long)
    With m_aChapters(lChap)
        .Count = .Count + 1
        ReDim Preserve .Positions(0 To .Count) As Long
        .Positions(.Count) = lPos
        If lPos > UBound(.Ranks) Then
            ReDim Preserve .Ranks(0 To m_lKeyCount) As Long
        End If
        .Ranks(lPos) = .Count
    End With
End Sub

Private Sub pvRemoveFromChapters(ByVal lPos As Long)
    Dim lChap           As Long

    For lChap = 0 To m_lChapterSlots - 1
        If m_aChapters(lChap).RefCount > 0 Then
            pvRemoveFromChapter lChap, lPos
        End If
    Next
End Sub

'--- a row leaving a chapter gets minus the rank of the row after it, so it still sits between its neighbours
Private Sub pvRemoveFromChapter(ByVal lChap As Long, ByVal lPos As Long)
    Dim lRank           As Long
    Dim lIdx            As Long

    lRank = pvGetChapterRank(lChap, lPos)
    If lRank <= 0 Then
        Exit Sub
    End If
    With m_aChapters(lChap)
        For lIdx = lRank To .Count - 1
            .Positions(lIdx) = .Positions(lIdx + 1)
            .Ranks(.Positions(lIdx)) = lIdx
        Next
        .Count = .Count - 1
        For lIdx = 1 To UBound(.Ranks)
            If .Ranks(lIdx) < -lRank Then
                .Ranks(lIdx) = .Ranks(lIdx) + 1
            End If
        Next
        .Ranks(lPos) = -lRank
        If .FetchRank >= lRank Then
            .FetchRank = .FetchRank - 1
        End If
    End With
End Sub

'--- drops the row at lPos from the filtered chapters it no longer matches
Private Sub pvRecheckChapters(ByVal lPos As Long)
    Dim lChap           As Long

    For lChap = 0 To m_lChapterSlots - 1
        If m_aChapters(lChap).RefCount > 0 And LenB(m_aChapters(lChap).Where) <> 0 Then
            If pvGetChapterRank(lChap, lPos) > 0 Then
                If Not pvMatchesChapter(lChap, lPos) Then
                    pvRemoveFromChapter lChap, lPos
                End If
            End If
        End If
    Next
End Sub

Private Function pvMatchesChapter(ByVal lChap As Long, ByVal lPos As Long) As Boolean
    Const FUNC_NAME     As String = "pvMatchesChapter"
    Dim hDb             As LongPtr
    Dim hStmt           As LongPtr
    Dim lIdx            As Long
    Dim lResult         As Long

    On Error GoTo EH
    hDb = m_oSession.frDbHandle
    With m_aChapters(lChap)
        hStmt = SqlitePrepare(hDb, "SELECT 1 FROM " & m_sTableSql & " WHERE " & m_sRowid & " = ?" & .ParamCount + 1 & " AND (" & .Where & ")")
        For lIdx = 0 To .ParamCount - 1
            lResult = SqliteBindVariant(hStmt, lIdx + 1, .Params(lIdx))
            If lResult <> SQLITE_OK Then
                SqliteFinalize hStmt
                On Error GoTo 0
                Err.Raise SqliteGetHResult(lResult), , SqliteGetError(hDb, lResult)
            End If
        Next
        Call stub_sqlite3_bind_int64(hStmt, .ParamCount + 1, m_aKeys(lPos - 1))
    End With
    pvMatchesChapter = SqliteStep(hDb, hStmt)
    SqliteFinalize hStmt
    Exit Function
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Function

'--- moves the rows of the chapters to their keyset positions after a reload, unsorted chapters follow the keyset order
Private Sub pvRemapChapters(aOldKeys() As Currency)
    Dim lChap           As Long
    Dim aRanks()        As Long
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim lPos            As Long

    For lChap = 0 To m_lChapterSlots - 1
        If m_aChapters(lChap).RefCount > 0 Then
            With m_aChapters(lChap)
                ReDim aRanks(0 To m_lKeyCount) As Long
                lCount = 0
                For lIdx = 1 To .Count
                    lPos = pvFindKeyPos(aOldKeys(.Positions(lIdx) - 1))
                    If lPos > 0 Then
                        If aRanks(lPos) = 0 Then
                            lCount = lCount + 1
                            .Positions(lCount) = lPos
                            aRanks(lPos) = lCount
                        End If
                    End If
                Next
                If Not .Sorted Then
                    lCount = 0
                    For lPos = 1 To m_lKeyCount
                        If aRanks(lPos) <> 0 Then
                            lCount = lCount + 1
                            .Positions(lCount) = lPos
                            aRanks(lPos) = lCount
                        End If
                    Next
                End If
                .Count = lCount
                .Ranks = aRanks
                .FetchRank = 0
            End With
        End If
    Next
End Sub

'--- consumer-owned DBID of kind DBKIND_NAME
Private Function pvAllocNameId(sName As String) As LongPtr
    Dim uId             As DBID

    uId.eKind = DBKIND_NAME
    uId.uName = AllocWStr(sName)
    pvAllocNameId = AllocMem(LenB(uId))
    Call CopyMemory(ByVal pvAllocNameId, uId, LenB(uId))
End Function

Private Function pvCheckAccessor(ByVal hAccessor As LongPtr, ByVal lDataPtr As LongPtr) As Long
    If Not m_oAccessors.frIsValid(hAccessor) Then
        pvCheckAccessor = DB_E_BADACCESSORHANDLE
    ElseIf (m_oAccessors.frFlags(hAccessor) And DBACCESSOR_ROWDATA) = 0 Then
        pvCheckAccessor = DB_E_BADACCESSORTYPE
    ElseIf m_oAccessors.frBindingCount(hAccessor) > 0 And lDataPtr = NULL_PTR Then
        pvCheckAccessor = E_INVALIDARG
    End If
End Function

'--- ordinals and values of the column bindings to write (ignored and default ones skipped), -1 when a value is bad
Private Function pvReadBindings(ByVal hAccessor As LongPtr, ByVal lDataPtr As LongPtr, aOrdinals() As Long, aValues() As Variant) As Long
    Dim lBindCount      As Long
    Dim lIdx            As Long
    Dim uBinding        As DBBINDING
    Dim lStatus         As Long
    Dim lBad            As Long

    lBindCount = m_oAccessors.frBindingCount(hAccessor)
    If lBindCount = 0 Then
        Exit Function
    End If
    ReDim aOrdinals(0 To lBindCount - 1) As Long
    ReDim aValues(0 To lBindCount - 1) As Variant
    For lIdx = 0 To lBindCount - 1
        m_oAccessors.frGetBinding hAccessor, lIdx, uBinding
        lStatus = DBSTATUS_S_OK
        If (uBinding.dwPart And DBPART_STATUS) <> 0 Then
            lStatus = PeekLong(lDataPtr + uBinding.obStatus)
        End If
        If uBinding.iOrdinal > 0 And lStatus <> DBSTATUS_S_IGNORE And lStatus <> DBSTATUS_S_DEFAULT Then
            lStatus = GetBindingValue(uBinding, lDataPtr, aValues(pvReadBindings))
            If lStatus = DBSTATUS_S_OK Then
                aOrdinals(pvReadBindings) = uBinding.iOrdinal
                pvReadBindings = pvReadBindings + 1
            Else
                If (uBinding.dwPart And DBPART_STATUS) <> 0 Then
                    Call PokeLong(lDataPtr + uBinding.obStatus, lStatus)
                End If
                lBad = lBad + 1
            End If
        End If
    Next
    If lBad > 0 Then
        pvReadBindings = -1
    End If
End Function

'--- runs an INSERT or UPDATE ... RETURNING rowid with the values bound in order, Empty when no row was written
Private Function pvExecuteWrite(sSql As String, aValues() As Variant, ByVal lCount As Long, Optional Rowid As Variant) As Variant
    Const FUNC_NAME     As String = "pvExecuteWrite"
    Dim hDb             As LongPtr
    Dim hStmt           As LongPtr
    Dim lIdx            As Long
    Dim lResult         As Long

    On Error GoTo EH
    hDb = m_oSession.frDbHandle
    hStmt = SqlitePrepare(hDb, sSql)
    For lIdx = 0 To lCount - 1
        lResult = SqliteBindVariant(hStmt, lIdx + 1, aValues(lIdx))
        If lResult <> SQLITE_OK Then
            SqliteFinalize hStmt
            On Error GoTo 0
            Err.Raise SqliteGetHResult(lResult), , SqliteGetError(hDb, lResult)
        End If
    Next
    If Not IsMissing(Rowid) Then
        Call stub_sqlite3_bind_int64(hStmt, lCount + 1, CCur(Rowid))
    End If
    '--- all changes of a RETURNING statement are made on the first step
    If SqliteStep(hDb, hStmt) Then
        pvExecuteWrite = stub_sqlite3_column_int64(hStmt, 0)
    End If
    SqliteFinalize hStmt
    Exit Function
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Function

'--- marks the row of hRow for deletion (deleted at once in immediate mode), returns the DBROWSTATUS
Private Function pvDeleteRow(ByVal hRow As LongPtr) As Long
    Const FUNC_NAME     As String = "pvDeleteRow"
    Dim lPos            As Long
    Dim lPend           As Long

    On Error GoTo EH
    If Not pvIsValidRow(hRow) Then
        pvDeleteRow = DBROWSTATUS_E_INVALID
        Exit Function
    End If
    lPos = m_aRows(hRow - 1).Position
    If pvIsDeletedPos(lPos) Then
        pvDeleteRow = DBROWSTATUS_E_DELETED
        Exit Function
    End If
    lPend = pvFindPending(lPos)
    If lPend < 0 Then
        lPend = pvAddPending(lPos, DBPENDINGSTATUS_DELETED)
    ElseIf m_aPending(lPend).Status = DBPENDINGSTATUS_DELETED Then
        pvDeleteRow = DBROWSTATUS_E_DELETED
        Exit Function
    ElseIf m_aPending(lPend).Status = DBPENDINGSTATUS_NEW Then
        '--- a pending insert never reaches the table
        pvDiscardPending lPend
        Exit Function
    Else
        m_aPending(lPend).Status = DBPENDINGSTATUS_DELETED
    End If
    If Not m_bDeferred Then
        pvApplyImmediate lPend
    End If
    Exit Function
EH:
    '--- the consumer gets DB_E_ERRORSOCCURRED, the SQLite message stays in IErrorInfo
    pvDeleteRow = pvGetErrorRowStatus(ComError(FUNC_NAME))
End Function

'--- Update or Undo of the pending changes of lCount rows (all pending rows when 0)
Private Function pvProcessPending(ByVal lCount As Long, ByVal lRowsPtr As LongPtr, ByVal lCountPtr As LongPtr, ByVal lRowsOutPtr As LongPtr, ByVal lStatusOutPtr As LongPtr, ByVal Undo As Boolean) As Long
    Dim aRows()         As LongPtr
    Dim aPos()          As Long
    Dim lIdx            As Long
    Dim lRowArrayPtr    As LongPtr
    Dim lStatusArrayPtr As LongPtr
    Dim lStatus         As Long
    Dim lPend           As Long
    Dim lGood           As Long
    Dim lBad            As Long

    pvClearOut lCountPtr, lRowsOutPtr, lStatusOutPtr
    If lCount > 0 And lRowsPtr = NULL_PTR Then
        pvProcessPending = E_INVALIDARG
        Exit Function
    End If
    '--- row handles to report (0 for rows that get a new handle) and their keyset positions
    If lCount = 0 Then
        lCount = m_lPendingCount
    End If
    If lCount = 0 Then
        Exit Function
    End If
    ReDim aRows(0 To lCount - 1) As LongPtr
    ReDim aPos(0 To lCount - 1) As Long
    For lIdx = 0 To lCount - 1
        If lRowsPtr = NULL_PTR Then
            aPos(lIdx) = m_aPending(lIdx).Position
        Else
            aRows(lIdx) = PeekPtr(lRowsPtr + lIdx * PTR_SIZE)
            If pvIsValidRow(aRows(lIdx)) Then
                aPos(lIdx) = m_aRows(aRows(lIdx) - 1).Position
            End If
        End If
    Next
    If lRowsOutPtr <> NULL_PTR Then
        lRowArrayPtr = AllocMem(lCount * PTR_SIZE)
    End If
    If lStatusOutPtr <> NULL_PTR Then
        lStatusArrayPtr = AllocMem(lCount * 4)
    End If
    For lIdx = 0 To lCount - 1
        lStatus = DBROWSTATUS_S_OK
        If aPos(lIdx) = 0 Then
            lStatus = DBROWSTATUS_E_INVALID
        Else
            lPend = pvFindPending(aPos(lIdx))
            If lPend >= 0 Then
                If Undo Then
                    pvDiscardPending lPend
                Else
                    lStatus = pvUpdatePending(lPend)
                End If
            End If
        End If
        If lRowArrayPtr <> 0 Then
            If aRows(lIdx) = 0 Then
                aRows(lIdx) = pvGetKeysetRow(aPos(lIdx))
            ElseIf lStatus <> DBROWSTATUS_E_INVALID Then
                m_aRows(aRows(lIdx) - 1).RefCount = m_aRows(aRows(lIdx) - 1).RefCount + 1
            End If
            Call PokePtr(lRowArrayPtr + lIdx * PTR_SIZE, aRows(lIdx))
        End If
        If lStatusArrayPtr <> 0 Then
            Call PokeLong(lStatusArrayPtr + lIdx * 4, lStatus)
        End If
        If lStatus = DBROWSTATUS_S_OK Then
            lGood = lGood + 1
        Else
            lBad = lBad + 1
        End If
    Next
    If lCountPtr <> NULL_PTR Then
        Call PokePtr(lCountPtr, lCount)
    End If
    If lRowsOutPtr <> NULL_PTR Then
        Call PokePtr(lRowsOutPtr, lRowArrayPtr)
    End If
    If lStatusOutPtr <> NULL_PTR Then
        Call PokePtr(lStatusOutPtr, lStatusArrayPtr)
    End If
    pvProcessPending = pvGetResult(lGood, lBad)
End Function

'--- writes one pending row, returns the DBROWSTATUS and keeps the SQLite message in IErrorInfo
Private Function pvUpdatePending(ByVal lPend As Long) As Long
    Const FUNC_NAME     As String = "pvUpdatePending"

    On Error GoTo EH
    pvApplyPending lPend
    Exit Function
EH:
    pvUpdatePending = pvGetErrorRowStatus(ComError(FUNC_NAME))
End Function

'--- immediate mode writes at once, a failed write is discarded
Private Sub pvApplyImmediate(ByVal lPend As Long)
    Const FUNC_NAME     As String = "pvApplyImmediate"
    Dim vErr            As Variant

    On Error GoTo EH
    pvApplyPending lPend
    Exit Sub
EH:
    vErr = PushError
    pvDiscardPending lPend
    PopRaiseError vErr, STR_MODULE_NAME, FUNC_NAME
End Sub

'--- writes a pending row to the table and forgets it, raises on SQLite errors with the row still pending
Private Sub pvApplyPending(ByVal lPend As Long)
    Dim lPos            As Long
    Dim aValues()       As Variant
    Dim lCount          As Long
    Dim sColumns        As String
    Dim sParams         As String
    Dim lCol            As Long
    Dim sName           As String
    Dim vRowid          As Variant

    lPos = m_aPending(lPend).Position
    If m_aPending(lPend).Status = DBPENDINGSTATUS_DELETED Then
        '--- a row deleted by another connection is gone as well
        vRowid = pvExecuteWrite("DELETE FROM " & m_sTableSql & " WHERE " & m_sRowid & " = ?1 RETURNING " & m_sRowid, aValues, 0, Rowid:=m_aKeys(lPos - 1))
        pvMarkDeleted lPos
        pvRemovePending lPend
        Exit Sub
    End If
    ReDim aValues(0 To m_lColumnCount - 1) As Variant
    For lCol = 0 To m_lColumnCount - 1
        If m_aPending(lPend).Changed(lCol) Then
            aValues(lCount) = GetColumnBindValue(m_aPending(lPend).Values(lCol), m_aColumnTypes(lCol + 1), m_eValueFlags)
            lCount = lCount + 1
            sName = QuoteIdentifier(m_aColumns(lCol).Name)
            sColumns = sColumns & IIf(lCount > 1, ", ", vbNullString) & sName
            sParams = sParams & IIf(lCount > 1, ", ", vbNullString) & IIf(m_aPending(lPend).Status = DBPENDINGSTATUS_NEW, vbNullString, sName & " = ") & "?" & lCount
        End If
    Next
    If m_aPending(lPend).Status = DBPENDINGSTATUS_NEW Then
        If lCount = 0 Then
            vRowid = pvExecuteWrite("INSERT INTO " & m_sTableSql & " DEFAULT VALUES RETURNING " & m_sRowid, aValues, 0)
        Else
            vRowid = pvExecuteWrite("INSERT INTO " & m_sTableSql & " (" & sColumns & ") VALUES (" & sParams & ") RETURNING " & m_sRowid, aValues, lCount)
        End If
    ElseIf lCount > 0 Then
        vRowid = pvExecuteWrite("UPDATE " & m_sTableSql & " SET " & sParams & " WHERE " & m_sRowid & " = ?" & (lCount + 1) & " RETURNING " & m_sRowid, aValues, lCount, Rowid:=m_aKeys(lPos - 1))
        If IsEmpty(vRowid) Then
            On Error GoTo 0
            Err.Raise DB_E_DELETEDROW, , "The row was deleted by another connection"
        End If
    End If
    '--- the row is read again on the next GetData, a changed rowid keeps its keyset position
    If Not IsEmpty(vRowid) Then
        m_aKeys(lPos - 1) = vRowid
        m_lKeysVersion = m_lKeysVersion + 1
    End If
    pvInvalidateRow lPos
    pvRemovePending lPend
    '--- like ADO's client cursor a written row stays in a filtered chapter only while it matches
    pvRecheckChapters lPos
End Sub

Private Function pvAddPending(ByVal lPos As Long, ByVal lStatus As Long) As Long
    If m_lPendingCount > UBound(m_aPending) Then
        ReDim Preserve m_aPending(0 To 2 * m_lPendingCount - 1) As UcsOsqPending
    End If
    With m_aPending(m_lPendingCount)
        .Position = lPos
        .Status = lStatus
        ReDim .Values(0 To m_lColumnCount - 1) As Variant
        ReDim .Changed(0 To m_lColumnCount - 1) As Boolean
    End With
    pvAddPending = m_lPendingCount
    m_lPendingCount = m_lPendingCount + 1
End Function

'--- forgets the pending changes of a row, a pending insert leaves a deleted row behind
Private Sub pvDiscardPending(ByVal lPend As Long)
    If m_aPending(lPend).Status = DBPENDINGSTATUS_NEW Then
        pvMarkDeleted m_aPending(lPend).Position
    End If
    pvRemovePending lPend
End Sub

Private Sub pvRemovePending(ByVal lPend As Long)
    m_lPendingCount = m_lPendingCount - 1
    If lPend < m_lPendingCount Then
        m_aPending(lPend) = m_aPending(m_lPendingCount)
    End If
    With m_aPending(m_lPendingCount)
        .Position = 0
        Erase .Values
        Erase .Changed
    End With
End Sub

Private Function pvFindPending(ByVal lPos As Long) As Long
    Dim lIdx            As Long

    For lIdx = 0 To m_lPendingCount - 1
        If m_aPending(lIdx).Position = lPos Then
            pvFindPending = lIdx
            Exit Function
        End If
    Next
    pvFindPending = -1
End Function

Private Function pvIsPendingNew(ByVal lPos As Long) As Boolean
    Dim lPend           As Long

    lPend = pvFindPending(lPos)
    If lPend >= 0 Then
        pvIsPendingNew = (m_aPending(lPend).Status = DBPENDINGSTATUS_NEW)
    End If
End Function

Private Function pvHasPendingValue(ByVal lPend As Long, ByVal lOrdinal As Long) As Boolean
    If lPend >= 0 Then
        pvHasPendingValue = m_aPending(lPend).Changed(lOrdinal - 1)
    End If
End Function

Private Function pvGetErrorRowStatus(ByVal hResult As Long) As Long
    Select Case hResult
    Case DB_E_INTEGRITYVIOLATION
        pvGetErrorRowStatus = DBROWSTATUS_E_INTEGRITYVIOLATION
    Case DB_SEC_E_PERMISSIONDENIED
        pvGetErrorRowStatus = DBROWSTATUS_E_PERMISSIONDENIED
    Case DB_E_DELETEDROW
        pvGetErrorRowStatus = DBROWSTATUS_E_DELETED
    Case Else
        pvGetErrorRowStatus = DBROWSTATUS_E_FAIL
    End Select
End Function

Private Sub pvClearOut(ByVal lCountPtr As LongPtr, ByVal lRowsPtr As LongPtr, ByVal lStatusPtr As LongPtr)
    If lCountPtr <> NULL_PTR Then
        Call PokePtr(lCountPtr, NULL_PTR)
    End If
    If lRowsPtr <> NULL_PTR Then
        Call PokePtr(lRowsPtr, NULL_PTR)
    End If
    If lStatusPtr <> NULL_PTR Then
        Call PokePtr(lStatusPtr, NULL_PTR)
    End If
End Sub

Private Sub pvStartForward()
    m_bHasRow = SqliteStep(m_oSession.frDbHandle, m_hStmt)
    m_bEof = Not m_bHasRow
    m_lFetchPos = 0
    If m_bEof Then
        SqliteReset m_hStmt
    End If
End Sub

'--- moves the statement to the next row, the first row may already be stepped (m_bHasRow)
Private Function pvStepForward() As Boolean
    If m_bStatic Then
        pvStepForward = (m_lFetchPos < m_lStaticCount)
    ElseIf m_bHasRow Then
        m_bHasRow = False
        pvStepForward = True
    ElseIf Not m_bEof Then
        If SqliteStep(m_oSession.frDbHandle, m_hStmt) Then
            pvStepForward = True
        Else
            m_bEof = True
            SqliteReset m_hStmt
        End If
    End If
End Function

Private Function pvFetchForward(ByVal lOffset As Long, ByVal lCount As Long, ByVal lObtainedPtr As LongPtr, ByVal lRowsPtr As LongPtr) As Long
    Dim lIdx            As Long
    Dim lArrayPtr       As LongPtr
    Dim bAllocated      As Boolean
    Dim aValues()       As Variant
    Dim lCol            As Long
    Dim hRow            As LongPtr

    If lOffset < 0 Then
        pvFetchForward = DB_E_CANTSCROLLBACKWARDS
        Exit Function
    End If
    If lCount < 0 Then
        pvFetchForward = DB_E_CANTFETCHBACKWARDS
        Exit Function
    End If
    For lIdx = 1 To lOffset
        If Not pvStepForward() Then
            pvFetchForward = DB_S_ENDOFROWSET
            Exit Function
        End If
        m_lFetchPos = m_lFetchPos + 1
    Next
    If lCount = 0 Then
        Exit Function
    End If
    lArrayPtr = PeekPtr(lRowsPtr)
    If lArrayPtr = NULL_PTR Then
        lArrayPtr = AllocMem(lCount * PTR_SIZE)
        bAllocated = True
    End If
    For lIdx = 0 To lCount - 1
        If Not pvStepForward() Then
            pvFetchForward = DB_S_ENDOFROWSET
            Exit For
        End If
        m_lFetchPos = m_lFetchPos + 1
        ReDim aValues(0 To m_lColumnCount) As Variant
        For lCol = 0 To m_lColumnCount - 1
            If m_bStatic Then
                aValues(lCol) = m_aStaticValues(lCol, m_lFetchPos - 1)
            Else
                aValues(lCol) = SqliteReadColumn(m_hStmt, lCol, m_aColumns(lCol).DbType, m_eValueFlags)
            End If
        Next
        hRow = pvAllocRow(m_lFetchPos, DBROWSTATUS_S_OK)
        m_aRows(hRow - 1).Values = aValues
        Call PokePtr(lArrayPtr + lIdx * PTR_SIZE, hRow)
        Call PokePtr(lObtainedPtr, lIdx + 1)
    Next
    If PeekPtr(lObtainedPtr) = 0 And bAllocated Then
        FreeMem lArrayPtr
    ElseIf bAllocated Then
        Call PokePtr(lRowsPtr, lArrayPtr)
    End If
End Function

Private Function pvAllocRow(ByVal lPos As Long, ByVal lStatus As Long) As LongPtr
    Dim lIdx            As Long

    If m_lFreeRow > 0 Then
        lIdx = m_lFreeRow - 1
        m_lFreeRow = m_aRows(lIdx).NextFree
    Else
        If m_lRowSlots > UBound(m_aRows) Then
            ReDim Preserve m_aRows(0 To 2 * m_lRowSlots - 1) As UcsOsqRow
        End If
        lIdx = m_lRowSlots
        m_lRowSlots = m_lRowSlots + 1
    End If
    With m_aRows(lIdx)
        .RefCount = 1
        .Position = lPos
        .Status = lStatus
        .BlockSlot = -1
        .NextFree = 0
        .Chapter = -1
        .Rank = 0
    End With
    pvAllocRow = lIdx + 1
End Function

Private Sub pvFreeRow(ByVal hRow As LongPtr)
    With m_aRows(hRow - 1)
        If .BlockSlot >= 0 Then
            m_aBlocks(.BlockSlot).Pins = m_aBlocks(.BlockSlot).Pins - 1
            .BlockSlot = -1
        End If
        Erase .Values
        .RefCount = 0
        .NextFree = m_lFreeRow
    End With
    m_lFreeRow = hRow
End Sub

Private Function pvIsValidRow(ByVal hRow As LongPtr) As Boolean
    If hRow >= 1 And hRow <= m_lRowSlots Then
        pvIsValidRow = (m_aRows(hRow - 1).RefCount > 0)
    End If
End Function

'--- keyset position of a bookmark, DBBMK_FIRST is 1 and DBBMK_LAST the row count
Private Function pvGetBookmarkPos(ByVal lSize As LongPtr, ByVal lBookmarkPtr As LongPtr, lPos As Long) As Long
    If lBookmarkPtr = NULL_PTR Then
        pvGetBookmarkPos = E_INVALIDARG
        Exit Function
    End If
    If lSize = 1 Then
        Select Case PeekByte(lBookmarkPtr)
        Case DBBMK_FIRST
            lPos = 1
        Case DBBMK_LAST
            lPos = m_lKeyCount
        Case Else
            pvGetBookmarkPos = DB_E_BADBOOKMARK
        End Select
    ElseIf lSize = LNG_BOOKMARK_SIZE Then
        lPos = PeekLong(lBookmarkPtr)
        If lPos < 1 Or lPos > m_lKeyCount Then
            pvGetBookmarkPos = DB_E_BADBOOKMARK
        End If
    Else
        pvGetBookmarkPos = DB_E_BADBOOKMARK
    End If
End Function

Private Sub pvSetRowResult(ByVal lRefCountsPtr As LongPtr, ByVal lStatusPtr As LongPtr, ByVal lIdx As Long, ByVal lRefCount As Long, ByVal lStatus As Long)
    If lRefCountsPtr <> NULL_PTR Then
        Call PokeLong(lRefCountsPtr + lIdx * 4, lRefCount)
    End If
    If lStatusPtr <> NULL_PTR Then
        Call PokeLong(lStatusPtr + lIdx * 4, lStatus)
    End If
End Sub

Private Function pvGetResult(ByVal lGood As Long, ByVal lBad As Long) As Long
    If lBad = 0 Then
        pvGetResult = S_OK
    ElseIf lGood = 0 Then
        pvGetResult = DB_E_ERRORSOCCURRED
    Else
        pvGetResult = DB_S_ERRORSOCCURRED
    End If
End Function

'=========================================================================
' Base class events
'=========================================================================

Private Sub Class_Initialize()
    Set m_oProps = New cOsqProperties
    InitRowsetProps m_oProps
    Set m_oAccessors = New cOsqAccessors
    ReDim m_aRows(0 To 15) As UcsOsqRow
    ReDim m_aDeleted(0 To 15) As Long
    ReDim m_aPending(0 To 3) As UcsOsqPending
    ReDim m_aChapters(0 To 3) As UcsOsqChapter
    m_lKeyIndexVersion = -1
End Sub

Private Sub Class_Terminate()
    SqliteFinalize m_hStmt
    SqliteFinalize m_hBlockStmt
    '--- the drop of a snapshot or an owned table a statement still reads blocked is retried by every rowset going away
    If Not m_oSession Is Nothing Then
        m_oSession.frDataSource.frReleaseTableOwners m_sSnapshotSql, m_sOwnedSql
    End If
    ComDestroyObject m_lHeaderPtr
End Sub
