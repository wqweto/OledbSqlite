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
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "cOsqRowset"

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const LNG_BLOCK_SIZE            As Long = 100
Private Const LNG_BOOKMARK_SIZE         As Long = 4
Private Const DBCOL_PROPID_BOOKMARK     As Long = 2
Private Const DB_INVALIDCOLUMN          As Long = -1

Private Enum UcsOsqRowsetMode
    ucsRsmKeyset
    ucsRsmForward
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
End Type

Private Type UcsOsqBlock
    Number                      As Long
    Stamp                       As Long
    Pins                        As Long
    Values()                    As Variant
    State()                     As Byte
End Type

Private m_pHeader                   As LongPtr
Private m_oSession                  As cOsqSession
Private m_oCommand                  As cOsqCommand
Private m_oProps                    As cOsqProperties
Private m_oAccessors                As cOsqAccessors
Private m_eMode                     As UcsOsqRowsetMode
Private m_sTableSql                 As String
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
Private m_hStmt                     As LongPtr
Private m_bHasRow                   As Boolean
Private m_bEof                      As Boolean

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
    Dim sRowid          As String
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
    '--- scrolling needs a rowid, views and WITHOUT ROWID tables stream forward-only
    Set oRequested = New cOsqProperties
    InitRowsetProps oRequested
    oRequested.frSetProperties lSetCount, lSetsPtr, ucsPsmRowset
    m_eMode = ucsRsmForward
    If sType = "table" And pvNeedsScrolling(oRequested) Then
        sRowid = pvGetRowidName(hDb)
        If LenB(sRowid) <> 0 Then
            m_eMode = ucsRsmKeyset
        End If
    End If
    pvFixProps
    hResult = m_oProps.frSetProperties(lSetCount, lSetsPtr, ucsPsmRowset, RequiredFailed:=lFailed)
    If lFailed > 0 Then
        frInitTable = DB_E_ERRORSOCCURRED
        Exit Function
    End If
    If m_eMode = ucsRsmKeyset Then
        m_hBlockStmt = SqlitePrepare(hDb, "SELECT " & sRowid & ", * FROM " & m_sTableSql & " WHERE " & sRowid & " BETWEEN ?1 AND ?2")
        pvLoadColumns m_hBlockStmt, 1, SampleTable:=True
        pvLoadKeys hDb, sRowid
        pvInitBlocks
    Else
        m_hStmt = SqlitePrepare(hDb, "SELECT * FROM " & m_sTableSql)
        pvLoadColumns m_hStmt, 0, SampleTable:=True
        pvStartForward
    End If
    pvCreateHeader
    frInitTable = hResult
    Exit Function
EH:
    frInitTable = ComError(FUNC_NAME)
End Function

'--- forward-only rowset over a statement of a command, takes over hStmt (already stepped once)
Friend Sub frInitStatement(oSession As cOsqSession, oCommand As cOsqCommand, ByVal hStmt As LongPtr, ByVal bHasRow As Boolean)
    Set m_oSession = oSession
    Set m_oCommand = oCommand
    m_eMode = ucsRsmForward
    m_hStmt = hStmt
    m_bHasRow = bHasRow
    m_bEof = Not bHasRow
    pvFixProps
    pvLoadColumns m_hStmt, 0, SampleTable:=False
    If m_bEof Then
        SqliteReset m_hStmt
    End If
    pvCreateHeader
End Sub

Friend Function frQueryInterface(ByVal riid As LongPtr, ByVal lObjectPtr As LongPtr) As Long
    frQueryInterface = ComQueryInterface(m_pHeader, riid, lObjectPtr)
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
    If lRowsPtr = 0 Then
        frAddRefRows = E_INVALIDARG
        Exit Function
    End If
    For lIdx = 0 To lCount - 1
        hRow = DerefPtr(lRowsPtr + lIdx * PTR_SIZE)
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

Friend Function frGetData(ByVal hRow As LongPtr, ByVal hAccessor As LongPtr, ByVal lDataPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetData"
    Dim bLoaded         As Boolean
    Dim lIdx            As Long
    Dim uBinding        As DBBINDING
    Dim lStatus         As Long
    Dim lGood           As Long
    Dim lBad            As Long

    On Error GoTo EH
    If Not pvIsValidRow(hRow) Then
        frGetData = DB_E_BADROWHANDLE
        Exit Function
    End If
    If Not m_oAccessors.frIsValid(hAccessor) Then
        frGetData = DB_E_BADACCESSORHANDLE
        Exit Function
    End If
    If (m_oAccessors.frFlags(hAccessor) And DBACCESSOR_ROWDATA) = 0 Then
        frGetData = DB_E_BADACCESSORTYPE
        Exit Function
    End If
    If m_oAccessors.frBindingCount(hAccessor) = 0 Then
        Exit Function
    End If
    If lDataPtr = 0 Then
        frGetData = E_INVALIDARG
        Exit Function
    End If
    '--- keyset values are read on the first column binding, bookmark-only accessors never touch the table
    bLoaded = (m_eMode <> ucsRsmKeyset)
    With m_aRows(hRow - 1)
        For lIdx = 0 To m_oAccessors.frBindingCount(hAccessor) - 1
            m_oAccessors.frGetBinding hAccessor, lIdx, uBinding
            If uBinding.iOrdinal = 0 Then
                lStatus = SetBindingValue(uBinding, lDataPtr, CLng(.Position))
            Else
                If Not bLoaded Then
                    If Not pvLoadKeysetRow(hRow) Then
                        frGetData = DB_E_DELETEDROW
                        Exit Function
                    End If
                    bLoaded = True
                End If
                If .BlockSlot >= 0 Then
                    lStatus = SetBindingValue(uBinding, lDataPtr, m_aBlocks(.BlockSlot).Values(uBinding.iOrdinal - 1, .BlockIndex))
                Else
                    lStatus = SetBindingValue(uBinding, lDataPtr, .Values(uBinding.iOrdinal - 1))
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

Friend Function frGetNextRows(ByVal hReserved As LongPtr, ByVal lOffset As LongPtr, ByVal lCount As LongPtr, ByVal lObtainedPtr As LongPtr, ByVal lRowsPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetNextRows"
    Dim lPos            As Long
    Dim lObtained       As Long

    On Error GoTo EH
    If lObtainedPtr = 0 Or lRowsPtr = 0 Then
        frGetNextRows = E_INVALIDARG
        Exit Function
    End If
    PokePtr lObtainedPtr, 0
    If m_eMode = ucsRsmForward Then
        frGetNextRows = pvFetchForward(lOffset, lCount, lObtainedPtr, lRowsPtr)
        Exit Function
    End If
    If lCount = 0 Then
        Exit Function
    End If
    lPos = m_lFetchPos + lOffset
    If lPos < 0 Then
        frGetNextRows = DB_E_BADSTARTPOSITION
        Exit Function
    End If
    If lCount > 0 Then
        frGetNextRows = pvFetchKeyset(lPos + 1, lCount, lObtainedPtr, lRowsPtr)
        lObtained = DerefPtr(lObtainedPtr)
        m_lFetchPos = lPos + lObtained
    Else
        frGetNextRows = pvFetchKeyset(lPos, lCount, lObtainedPtr, lRowsPtr)
        lObtained = DerefPtr(lObtainedPtr)
        m_lFetchPos = lPos - lObtained
    End If
    If m_lFetchPos > m_lKeyCount Then
        m_lFetchPos = m_lKeyCount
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
    If lRowsPtr = 0 Then
        frReleaseRows = E_INVALIDARG
        Exit Function
    End If
    For lIdx = 0 To lCount - 1
        hRow = DerefPtr(lRowsPtr + lIdx * PTR_SIZE)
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

Friend Function frRestartPosition(ByVal hReserved As LongPtr) As Long
    Const FUNC_NAME     As String = "frRestartPosition"

    On Error GoTo EH
    If m_eMode = ucsRsmForward Then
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

Friend Function frCompare(ByVal hReserved As LongPtr, ByVal lSize1 As LongPtr, ByVal lBookmark1Ptr As LongPtr, ByVal lSize2 As LongPtr, ByVal lBookmark2Ptr As LongPtr, ByVal lComparisonPtr As LongPtr) As Long
    Dim lPos1           As Long
    Dim lPos2           As Long
    Dim lResult         As Long

    If lComparisonPtr = 0 Then
        frCompare = E_INVALIDARG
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
    '--- DBBMK_FIRST/DBBMK_LAST compare only for equality
    If lSize1 = 1 Or lSize2 = 1 Then
        If lSize1 = lSize2 And DerefByte(lBookmark1Ptr) = DerefByte(lBookmark2Ptr) Then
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
    PokeLong lComparisonPtr, lResult
End Function

Friend Function frGetRowsAt(ByVal hReserved1 As LongPtr, ByVal hReserved2 As LongPtr, ByVal lSize As LongPtr, ByVal lBookmarkPtr As LongPtr, ByVal lOffset As LongPtr, ByVal lCount As LongPtr, ByVal lObtainedPtr As LongPtr, ByVal lRowsPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetRowsAt"
    Dim lPos            As Long

    On Error GoTo EH
    If lObtainedPtr = 0 Or lRowsPtr = 0 Then
        frGetRowsAt = E_INVALIDARG
        Exit Function
    End If
    PokePtr lObtainedPtr, 0
    frGetRowsAt = pvGetBookmarkPos(lSize, lBookmarkPtr, lPos)
    If frGetRowsAt < 0 Or lCount = 0 Then
        Exit Function
    End If
    frGetRowsAt = pvFetchKeyset(lPos + lOffset, lCount, lObtainedPtr, lRowsPtr)
    Exit Function
EH:
    frGetRowsAt = ComError(FUNC_NAME)
End Function

Friend Function frGetRowsByBookmark(ByVal hReserved As LongPtr, ByVal lCount As LongPtr, ByVal lSizesPtr As LongPtr, ByVal lBookmarksPtr As LongPtr, ByVal lRowsPtr As LongPtr, ByVal lStatusPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetRowsByBookmark"
    Dim lIdx            As Long
    Dim lSize           As LongPtr
    Dim lPos            As Long
    Dim hRow            As LongPtr
    Dim lStatus         As Long
    Dim lGood           As Long
    Dim lBad            As Long

    On Error GoTo EH
    If lCount = 0 Then
        Exit Function
    End If
    If lSizesPtr = 0 Or lBookmarksPtr = 0 Or lRowsPtr = 0 Then
        frGetRowsByBookmark = E_INVALIDARG
        Exit Function
    End If
    For lIdx = 0 To lCount - 1
        hRow = 0
        lSize = DerefPtr(lSizesPtr + lIdx * PTR_SIZE)
        lStatus = DBROWSTATUS_E_INVALID
        If lSize = LNG_BOOKMARK_SIZE Then
            If pvGetBookmarkPos(lSize, DerefPtr(lBookmarksPtr + lIdx * PTR_SIZE), lPos) = S_OK Then
                hRow = pvGetKeysetRow(lPos)
                lStatus = m_aRows(hRow - 1).Status
                If lStatus <> DBROWSTATUS_S_OK Then
                    pvFreeRow hRow
                    hRow = 0
                End If
            End If
        End If
        PokePtr lRowsPtr + lIdx * PTR_SIZE, hRow
        If lStatusPtr <> 0 Then
            PokeLong lStatusPtr + lIdx * 4, lStatus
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

Friend Function frHash(ByVal hReserved As LongPtr, ByVal lCount As LongPtr, ByVal lSizesPtr As LongPtr, ByVal lBookmarksPtr As LongPtr, ByVal lHashesPtr As LongPtr, ByVal lStatusPtr As LongPtr) As Long
    Dim lIdx            As Long
    Dim lSize           As LongPtr
    Dim lPos            As Long
    Dim lStatus         As Long
    Dim lGood           As Long
    Dim lBad            As Long

    If lCount = 0 Then
        Exit Function
    End If
    If lSizesPtr = 0 Or lBookmarksPtr = 0 Or lHashesPtr = 0 Then
        frHash = E_INVALIDARG
        Exit Function
    End If
    For lIdx = 0 To lCount - 1
        lSize = DerefPtr(lSizesPtr + lIdx * PTR_SIZE)
        lPos = 0
        lStatus = DBROWSTATUS_E_INVALID
        If lSize = LNG_BOOKMARK_SIZE Then
            If pvGetBookmarkPos(lSize, DerefPtr(lBookmarksPtr + lIdx * PTR_SIZE), lPos) = S_OK Then
                lStatus = DBROWSTATUS_S_OK
            End If
        End If
        PokePtr lHashesPtr + lIdx * PTR_SIZE, lPos
        If lStatusPtr <> 0 Then
            PokeLong lStatusPtr + lIdx * 4, lStatus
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

Friend Function frGetApproximatePosition(ByVal hReserved As LongPtr, ByVal lSize As LongPtr, ByVal lBookmarkPtr As LongPtr, ByVal lPositionPtr As LongPtr, ByVal lRowsPtr As LongPtr) As Long
    Dim lPos            As Long

    If lSize <> 0 Then
        frGetApproximatePosition = pvGetBookmarkPos(lSize, lBookmarkPtr, lPos)
        If frGetApproximatePosition < 0 Then
            Exit Function
        End If
        If lPos > m_lKeyCount Then
            lPos = m_lKeyCount
        End If
        If lPositionPtr <> 0 Then
            PokePtr lPositionPtr, lPos
        End If
    End If
    If lRowsPtr <> 0 Then
        PokePtr lRowsPtr, m_lKeyCount
    End If
End Function

Friend Function frGetRowsAtRatio(ByVal hReserved1 As LongPtr, ByVal hReserved2 As LongPtr, ByVal lNumerator As LongPtr, ByVal lDenominator As LongPtr, ByVal lCount As LongPtr, ByVal lObtainedPtr As LongPtr, ByVal lRowsPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetRowsAtRatio"
    Dim lPos            As Long

    On Error GoTo EH
    If lObtainedPtr = 0 Or lRowsPtr = 0 Then
        frGetRowsAtRatio = E_INVALIDARG
        Exit Function
    End If
    PokePtr lObtainedPtr, 0
    If lDenominator = 0 Or lNumerator < 0 Or lNumerator > lDenominator Then
        frGetRowsAtRatio = DB_E_BADRATIO
        Exit Function
    End If
    If lCount = 0 Then
        Exit Function
    End If
    lPos = Int(CDbl(lNumerator) * m_lKeyCount / lDenominator)
    If lCount > 0 Then
        lPos = lPos + 1
    End If
    frGetRowsAtRatio = pvFetchKeyset(lPos, lCount, lObtainedPtr, lRowsPtr)
    Exit Function
EH:
    frGetRowsAtRatio = ComError(FUNC_NAME)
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
    If lCountPtr = 0 Or lInfoPtr = 0 Or lStringsBufferPtr = 0 Then
        frGetColumnInfo = E_INVALIDARG
        Exit Function
    End If
    PokePtr lCountPtr, 0
    PokePtr lInfoPtr, 0
    PokePtr lStringsBufferPtr, 0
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
    ZeroMem lOutPtr, lCount * lInfoSize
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
                uInfo.dwFlags = .Flags
                uInfo.ulColumnSize = .Size
                uInfo.wType = .DbType
                uInfo.bPrecision = .Precision
                uInfo.bScale = .Scale
            End With
            uInfo.columnid.eKind = DBKIND_NAME
            uInfo.columnid.uName = uInfo.pwszName
        End If
        CopyMem lOutPtr + (lIdx - lFirst) * lInfoSize, VarPtr(uInfo), lInfoSize
    Next
    PokePtr lCountPtr, lCount
    PokePtr lInfoPtr, lOutPtr
    PokePtr lStringsBufferPtr, lBufferPtr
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
    Dim lGood           As Long
    Dim lBad            As Long

    On Error GoTo EH
    If lCount = 0 Then
        Exit Function
    End If
    If lColumnIdsPtr = 0 Or lColumnsPtr = 0 Then
        frMapColumnIDs = E_INVALIDARG
        Exit Function
    End If
    lIdSize = LenB(uColumnId)
    For lIdx = 0 To lCount - 1
        CopyMem VarPtr(uColumnId), lColumnIdsPtr + lIdx * lIdSize, lIdSize
        lOrdinal = DB_INVALIDCOLUMN
        Select Case uColumnId.eKind
        Case DBKIND_NAME, DBKIND_GUID_NAME, DBKIND_PGUID_NAME
            sName = StrFromPtrW(uColumnId.uName)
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
            End If
        End Select
        PokePtr lColumnsPtr + lIdx * PTR_SIZE, lOrdinal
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
    frGetAvailableColumns = E_NOTIMPL
End Function

Friend Function frGetColumnsRowset(ByVal lUnkOuter As LongPtr, ByVal lCount As LongPtr, ByVal lColumnsPtr As LongPtr, ByVal riid As LongPtr, ByVal lSetCount As Long, ByVal lSetsPtr As LongPtr, ByVal lRowsetPtr As LongPtr) As Long
    frGetColumnsRowset = E_NOTIMPL
End Function

'--- IRowsetInfo

Friend Function frGetProperties(ByVal lIdSetCount As Long, ByVal lIdSetsPtr As LongPtr, ByVal lSetCountPtr As LongPtr, ByVal lSetsPtr As LongPtr) As Long
    frGetProperties = m_oProps.frGetProperties(lIdSetCount, lIdSetsPtr, lSetCountPtr, lSetsPtr, ucsPsmRowset)
End Function

Friend Function frGetReferencedRowset(ByVal lOrdinal As LongPtr, ByVal riid As LongPtr, ByVal lRowsetPtr As LongPtr) As Long
    If lRowsetPtr = 0 Then
        frGetReferencedRowset = E_INVALIDARG
        Exit Function
    End If
    PokePtr lRowsetPtr, 0
    If lOrdinal < 0 Or lOrdinal > m_lColumnCount Or (lOrdinal = 0 And m_eMode <> ucsRsmKeyset) Then
        frGetReferencedRowset = DB_E_BADORDINAL
    ElseIf lOrdinal > 0 Then
        frGetReferencedRowset = DB_E_NOTAREFERENCECOLUMN
    Else
        frGetReferencedRowset = frQueryInterface(riid, lRowsetPtr)
    End If
End Function

Friend Function frGetSpecification(ByVal riid As LongPtr, ByVal lSpecificationPtr As LongPtr) As Long
    If lSpecificationPtr = 0 Then
        frGetSpecification = E_INVALIDARG
        Exit Function
    End If
    PokePtr lSpecificationPtr, 0
    If Not m_oCommand Is Nothing Then
        frGetSpecification = m_oCommand.frQueryInterface(riid, lSpecificationPtr)
    Else
        frGetSpecification = m_oSession.frQueryInterface(riid, lSpecificationPtr)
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
    frDeleteRows = E_NOTIMPL
End Function

Friend Function frSetData(ByVal hRow As LongPtr, ByVal hAccessor As LongPtr, ByVal lDataPtr As LongPtr) As Long
    frSetData = E_NOTIMPL
End Function

Friend Function frInsertRow(ByVal hReserved As LongPtr, ByVal hAccessor As LongPtr, ByVal lDataPtr As LongPtr, ByVal lRowPtr As LongPtr) As Long
    frInsertRow = E_NOTIMPL
End Function

'--- IConnectionPointContainer

Friend Function frEnumConnectionPoints(ByVal lEnumPtr As LongPtr) As Long
    frEnumConnectionPoints = E_NOTIMPL
End Function

Friend Function frFindConnectionPoint(ByVal riid As LongPtr, ByVal lPointPtr As LongPtr) As Long
    If lPointPtr <> 0 Then
        PokePtr lPointPtr, 0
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
                pvResolveTable = vType
                Exit Function
            End If
        Next
    ElseIf lCount = 2 Then
        vType = pvQueryType(aParts(0), aParts(1))
        If Not IsEmpty(vType) Then
            m_sTableSql = QuoteIdentifier(aParts(0)) & "." & QuoteIdentifier(aParts(1))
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

Private Function pvNeedsScrolling(oRequested As cOsqProperties) As Boolean
    Dim vID             As Variant

    For Each vID In Array(DBPROP_IRowsetLocate, DBPROP_IRowsetScroll, DBPROP_BOOKMARKS, DBPROP_CANSCROLLBACKWARDS, DBPROP_CANFETCHBACKWARDS, DBPROP_IRowsetIdentity)
        If oRequested.frValue(ucsPsRowset, vID) = True Then
            pvNeedsScrolling = True
            Exit Function
        End If
    Next
End Function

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
                DBPROP_IRowsetIdentity, DBPROP_ORDEREDBOOKMARKS, DBPROP_QUICKRESTART, DBPROP_BOOKMARKSKIPPED)
            .frFix ucsPsRowset, vID, bKeyset
        Next
        For Each vID In Array(DBPROP_IRowsetChange, DBPROP_IRowsetUpdate, DBPROP_IRowsetResynch, DBPROP_IRowsetRefresh, DBPROP_IRowsetFind, _
                DBPROP_IRowsetIndex, DBPROP_IRowsetView, DBPROP_IRowsetBookmark, DBPROP_IColumnsRowset, DBPROP_IConnectionPointContainer, _
                DBPROP_ISequentialStream, DBPROP_IStream, DBPROP_IStorage, DBPROP_ILockBytes, DBPROP_IChapteredRowset, DBPROP_IMultipleResults, _
                DBPROP_OTHERINSERT, DBPROP_LITERALBOOKMARKS, DBPROP_LITERALIDENTITY, DBPROP_CHANGEINSERTEDROWS, DBPROP_MAYWRITECOLUMN)
            .frFix ucsPsRowset, vID, False
        Next
        For Each vID In Array(DBPROP_CANHOLDROWS, DBPROP_IMMOBILEROWS, DBPROP_SERVERCURSOR, DBPROP_IRowset, DBPROP_IAccessor, _
                DBPROP_IColumnsInfo, DBPROP_IConvertType, DBPROP_IRowsetInfo, DBPROP_ISupportErrorInfo)
            .frFix ucsPsRowset, vID, True
        Next
        .frFix ucsPsRowset, DBPROP_UPDATABILITY, 0&
        .frFix ucsPsRowset, DBPROP_BOOKMARKTYPE, CLng(DBPROPVAL_BMK_NUMERIC)
        .frFix ucsPsRowset, DBPROP_MAXOPENROWS, 0&
    End With
End Sub

Private Sub pvCreateHeader()
    If m_eMode = ucsRsmKeyset Then
        m_pHeader = ComCreateObject(ObjPtr(Me), Array(ucsIfcRowsetScroll, ucsIfcRowsetAccessor, ucsIfcRowsetColumnsInfo, ucsIfcRowsetConvertType, _
            ucsIfcRowsetInfo, ucsIfcRowsetIdentity, ucsIfcSupportErrorInfo))
    Else
        m_pHeader = ComCreateObject(ObjPtr(Me), Array(ucsIfcRowset, ucsIfcRowsetAccessor, ucsIfcRowsetColumnsInfo, ucsIfcRowsetConvertType, _
            ucsIfcRowsetInfo, ucsIfcSupportErrorInfo))
    End If
End Sub

'--- column names and types from hStmt starting at lFirstCol, untyped columns use a sample value
Private Sub pvLoadColumns(ByVal hStmt As LongPtr, ByVal lFirstCol As Long, ByVal SampleTable As Boolean)
    Dim lIdx            As Long
    Dim lValueType      As Long
    Dim lTextSize       As Long

    lTextSize = m_oSession.frDataSource.frTextColumnSize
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
        InitColumnType m_aColumns(lIdx), lValueType, lTextSize
        m_aColumnTypes(lIdx + 1) = m_aColumns(lIdx).DbType
    Next
End Sub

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

Private Sub pvLoadKeys(ByVal hDb As LongPtr, sRowid As String)
    Const FUNC_NAME     As String = "pvLoadKeys"
    Dim hStmt           As LongPtr

    On Error GoTo EH
    hStmt = SqlitePrepare(hDb, "SELECT " & sRowid & " FROM " & m_sTableSql & " ORDER BY " & sRowid)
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
    Exit Sub
EH:
    SqliteFinalize hStmt
    RaiseError FUNC_NAME
End Sub

Private Sub pvInitBlocks()
    Dim lIdx            As Long

    m_lBlockCount = m_oSession.frDataSource.frRowCacheRows \ LNG_BLOCK_SIZE
    If m_lBlockCount < 2 Then
        m_lBlockCount = 2
    End If
    ReDim m_aBlocks(0 To m_lBlockCount - 1) As UcsOsqBlock
    For lIdx = 0 To m_lBlockCount - 1
        m_aBlocks(lIdx).Number = -1
    Next
End Sub

'--- cache slot for keyset block lBlock, reuses the least recently used unpinned slot (values not loaded yet)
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
    End If
    With m_aBlocks(lOldest)
        .Number = lBlock
        .Stamp = m_lStamp
        ReDim .Values(0 To m_lColumnCount, 0 To LNG_BLOCK_SIZE - 1) As Variant
        ReDim .State(0 To LNG_BLOCK_SIZE - 1) As Byte
    End With
    pvGetBlock = lOldest
End Function

'--- loads row lIdx of a cache block, sequential access reads ahead to the end of the block
Private Sub pvLoadRows(ByVal lSlot As Long, ByVal lIdx As Long)
    Const FUNC_NAME     As String = "pvLoadRows"
    Dim hDb             As LongPtr
    Dim lBase           As Long
    Dim lFirst          As Long
    Dim lLast           As Long
    Dim lKey            As Long
    Dim cyRowid         As Currency
    Dim lCol            As Long

    On Error GoTo EH
    hDb = m_oSession.frDbHandle
    lBase = m_aBlocks(lSlot).Number * LNG_BLOCK_SIZE
    lFirst = lBase + lIdx
    lLast = lFirst
    If lFirst = m_lNextKey Then
        lLast = lBase + LNG_BLOCK_SIZE - 1
        If lLast >= m_lKeyCount Then
            lLast = m_lKeyCount - 1
        End If
        For lKey = lFirst + 1 To lLast
            If m_aBlocks(lSlot).State(lKey - lBase) <> ucsRwsNotLoaded Then
                lLast = lKey - 1
                Exit For
            End If
        Next
    End If
    For lKey = lFirst To lLast
        m_aBlocks(lSlot).State(lKey - lBase) = ucsRwsDeleted
    Next
    Call stub_sqlite3_bind_int64(m_hBlockStmt, 1, m_aKeys(lFirst))
    Call stub_sqlite3_bind_int64(m_hBlockStmt, 2, m_aKeys(lLast))
    lKey = lFirst
    '--- both the keys and the range scan are ordered by rowid, rows deleted since stay ucsRwsDeleted
    Do While SqliteStep(hDb, m_hBlockStmt)
        cyRowid = stub_sqlite3_column_int64(m_hBlockStmt, 0)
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
            For lCol = 0 To m_lColumnCount - 1
                m_aBlocks(lSlot).Values(lCol, lKey - lBase) = SqliteReadColumn(m_hBlockStmt, lCol + 1, m_aColumns(lCol).DbType)
            Next
            m_aBlocks(lSlot).State(lKey - lBase) = ucsRwsPresent
            lKey = lKey + 1
        End If
    Loop
    SqliteReset m_hBlockStmt
    m_lNextKey = lLast + 1
    Exit Sub
EH:
    SqliteReset m_hBlockStmt
    RaiseError FUNC_NAME
End Sub

'--- pins the cache block of a keyset row and loads its values, False when the row was deleted
Private Function pvLoadKeysetRow(ByVal hRow As LongPtr) As Boolean
    Dim lPos            As Long
    Dim lSlot           As Long
    Dim lIdx            As Long

    lPos = m_aRows(hRow - 1).Position
    lSlot = m_aRows(hRow - 1).BlockSlot
    lIdx = (lPos - 1) Mod LNG_BLOCK_SIZE
    If lSlot < 0 Then
        lSlot = pvGetBlock((lPos - 1) \ LNG_BLOCK_SIZE)
        m_aBlocks(lSlot).Pins = m_aBlocks(lSlot).Pins + 1
        m_aRows(hRow - 1).BlockSlot = lSlot
        m_aRows(hRow - 1).BlockIndex = lIdx
    End If
    If m_aBlocks(lSlot).State(lIdx) = ucsRwsNotLoaded Then
        pvLoadRows lSlot, lIdx
    End If
    pvLoadKeysetRow = (m_aBlocks(lSlot).State(lIdx) = ucsRwsPresent)
End Function

'--- new row handle for keyset position lPos (1-based), values are loaded on the first GetData
Private Function pvGetKeysetRow(ByVal lPos As Long) As LongPtr
    pvGetKeysetRow = pvAllocRow(lPos, DBROWSTATUS_S_OK)
End Function
'--- fetches lCount rows starting at position lStart, backwards when lCount < 0
Private Function pvFetchKeyset(ByVal lStart As Long, ByVal lCount As Long, ByVal lObtainedPtr As LongPtr, ByVal lRowsPtr As LongPtr) As Long
    Dim lStep           As Long
    Dim lWanted         As Long
    Dim lAvailable      As Long
    Dim lObtained       As Long
    Dim lArrayPtr       As LongPtr
    Dim lIdx            As Long

    lStep = IIf(lCount < 0, -1, 1)
    lWanted = Abs(lCount)
    If lStart >= 1 And lStart <= m_lKeyCount Then
        lAvailable = IIf(lStep > 0, m_lKeyCount - lStart + 1, lStart)
    End If
    lObtained = IIf(lWanted < lAvailable, lWanted, lAvailable)
    If lObtained = 0 Then
        pvFetchKeyset = DB_S_ENDOFROWSET
        Exit Function
    End If
    lArrayPtr = DerefPtr(lRowsPtr)
    If lArrayPtr = 0 Then
        lArrayPtr = AllocMem(lObtained * PTR_SIZE)
        PokePtr lRowsPtr, lArrayPtr
    End If
    For lIdx = 0 To lObtained - 1
        PokePtr lArrayPtr + lIdx * PTR_SIZE, pvGetKeysetRow(lStart + lIdx * lStep)
        PokePtr lObtainedPtr, lIdx + 1
    Next
    If lObtained < lWanted Then
        pvFetchKeyset = DB_S_ENDOFROWSET
    End If
End Function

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
    If m_bHasRow Then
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
    lArrayPtr = DerefPtr(lRowsPtr)
    If lArrayPtr = 0 Then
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
            aValues(lCol) = SqliteReadColumn(m_hStmt, lCol, m_aColumns(lCol).DbType)
        Next
        hRow = pvAllocRow(m_lFetchPos, DBROWSTATUS_S_OK)
        m_aRows(hRow - 1).Values = aValues
        PokePtr lArrayPtr + lIdx * PTR_SIZE, hRow
        PokePtr lObtainedPtr, lIdx + 1
    Next
    If DerefPtr(lObtainedPtr) = 0 And bAllocated Then
        FreeMem lArrayPtr
    ElseIf bAllocated Then
        PokePtr lRowsPtr, lArrayPtr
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
    If lBookmarkPtr = 0 Then
        pvGetBookmarkPos = E_INVALIDARG
        Exit Function
    End If
    If lSize = 1 Then
        Select Case DerefByte(lBookmarkPtr)
        Case DBBMK_FIRST
            lPos = 1
        Case DBBMK_LAST
            lPos = m_lKeyCount
        Case Else
            pvGetBookmarkPos = DB_E_BADBOOKMARK
        End Select
    ElseIf lSize = LNG_BOOKMARK_SIZE Then
        lPos = DerefLong(lBookmarkPtr)
        If lPos < 1 Or lPos > m_lKeyCount Then
            pvGetBookmarkPos = DB_E_BADBOOKMARK
        End If
    Else
        pvGetBookmarkPos = DB_E_BADBOOKMARK
    End If
End Function

Private Sub pvSetRowResult(ByVal lRefCountsPtr As LongPtr, ByVal lStatusPtr As LongPtr, ByVal lIdx As Long, ByVal lRefCount As Long, ByVal lStatus As Long)
    If lRefCountsPtr <> 0 Then
        PokeLong lRefCountsPtr + lIdx * 4, lRefCount
    End If
    If lStatusPtr <> 0 Then
        PokeLong lStatusPtr + lIdx * 4, lStatus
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
End Sub

Private Sub Class_Terminate()
    SqliteFinalize m_hStmt
    SqliteFinalize m_hBlockStmt
    ComDestroyObject m_pHeader
End Sub
