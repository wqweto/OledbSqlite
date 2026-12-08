VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cOsqView"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=========================================================================
'
' OledbSqlite
' OLE DB view over a keyset rowset: the IViewFilter criteria become the
' WHERE and the IViewSort columns the ORDER BY of a query on the table,
' IViewChapter opens a chapter of the rowset with the rows it returns
'
' Text compares and sorts like ADO's client cursor unless
' DBCOMPAREOPS_CASESENSITIVE is set: comparisons and ORDER BY go through
' osq_sortkey() (CompareString keys of the user locale, case, kana type
' and width ignored), LIKE patterns become GLOB with a [Xx] class per
' letter (Unicode aware, unlike NOCASE and LIKE).
'
' Field LIKE 'MATCH(query)' (or = / <>) runs query as an FTS query on the
' column, 'MATCH(Column: query)' on another text column, 'MATCH({Name
' Code}: query)' on the listed columns and 'MATCH(*: query)' on all text
' columns (the words may be in different columns), see cOsqFts for where
' the full-text indexes come from.
'
' Field LIKE 'GLOB(pattern)' (or = / <>) matches the column with pattern,
' where * and ? are wildcards (case ignored as above), for what ADO's LIKE
' rejects as in 'GLOB(*123)' (ends with 123), | separates alternatives as
' in 'GLOB(*123|*45*)' (one row of criteria instead of several).
'
' Field LIKE 'REGEXP(pattern)' (or = / <>) becomes Field REGEXP pattern,
' the regexp() that SqliteRegisterRegexp gave the connection: SQLite's
' ext/misc/regexp.c or VBScript.RegExp, by the Regexp Engine option.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "cOsqView"

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const DBCOMPAREOPS_MODIFIERS    As Long = DBCOMPAREOPS_CASESENSITIVE Or DBCOMPAREOPS_CASEINSENSITIVE
Private Const STR_MATCH_PREFIX          As String = "MATCH("
Private Const STR_MATCH_ALL             As String = "*"
Private Const STR_GLOB_PREFIX           As String = "GLOB("
Private Const STR_GLOB_SEPARATOR        As String = "|"
Private Const STR_REGEXP_PREFIX         As String = "REGEXP("
Private Const STR_MARKER_SUFFIX         As String = ")"

Private m_lHeaderPtr                As LongPtr
Private m_oRowset                   As cOsqRowset
Private m_oAccessors                As cOsqAccessors
Private m_aColumnTypes()            As Long
Private m_lFilterRows               As Long
Private m_lFilterBindCount          As Long
Private m_baFilterBindings()        As Byte
Private m_aFilterOps()              As Long
Private m_aFilterValues()           As Variant
Private m_sWhere                    As String
Private m_aParams()                 As Variant
Private m_lParamCount               As Long
Private m_bHasMatch                 As Boolean
Private m_lSortCount                As Long
Private m_aSortColumns()            As Long
Private m_aSortOrders()             As Long
Private m_sOrderBy                  As String

'=========================================================================
' Error management
'=========================================================================

Private Function ComError(sFunction As String) As Long
    ComError = PopComError(PushError, STR_MODULE_NAME, sFunction)
End Function

'=========================================================================
' Properties
'=========================================================================

Friend Property Get frAccessors() As cOsqAccessors
    Set frAccessors = m_oAccessors
End Property

'=========================================================================
' Methods
'=========================================================================

'--- returns the view with one reference on interface riid, accessors are shared with the rowset
'--- (ADO passes SetFilter an accessor created on the rowset)
Friend Function frInit(oRowset As cOsqRowset, ByVal lIidPtr As LongPtr, ByVal lViewPtr As LongPtr) As Long
    Set m_oRowset = oRowset
    Set m_oAccessors = m_oRowset.frAccessors
    m_oRowset.frCopyColumnTypes m_aColumnTypes
    frInit = ComQueryInterface(m_lHeaderPtr, lIidPtr, lViewPtr)
End Function

'--- filter and sort as one value, a chapter keeps it to recreate its view
Friend Function frGetSpec() As Variant
    frGetSpec = Array(m_lFilterRows, m_lFilterBindCount, m_baFilterBindings, m_aFilterOps, m_aFilterValues, m_sWhere, m_aParams, m_lParamCount, _
        m_lSortCount, m_aSortColumns, m_aSortOrders, m_sOrderBy, m_bHasMatch)
End Function

Friend Sub frSetSpec(vSpec As Variant)
    m_lFilterRows = vSpec(0)
    m_lFilterBindCount = vSpec(1)
    m_baFilterBindings = vSpec(2)
    m_aFilterOps = vSpec(3)
    m_aFilterValues = vSpec(4)
    m_sWhere = vSpec(5)
    m_aParams = vSpec(6)
    m_lParamCount = vSpec(7)
    m_lSortCount = vSpec(8)
    m_aSortColumns = vSpec(9)
    m_aSortOrders = vSpec(10)
    m_sOrderBy = vSpec(11)
    m_bHasMatch = vSpec(12)
End Sub

'--- condition of an IRowsetFind criteria value on oRowset, built as a filter criteria (the view is not handed out)
Friend Function frBuildFindCondition(oRowset As cOsqRowset, ByVal lOrdinal As Long, ByVal lOp As Long, vValue As Variant, aParams() As Variant, _
            lParamCount As Long, sExpr As String) As Long
    Const FUNC_NAME     As String = "frBuildFindCondition"
    Dim bHasMatch       As Boolean

    On Error GoTo EH
    Set m_oRowset = oRowset
    m_oRowset.frCopyColumnTypes m_aColumnTypes
    frBuildFindCondition = pvBuildCondition(lOrdinal, lOp, vValue, aParams, lParamCount, bHasMatch, sExpr)
    Set m_oRowset = Nothing
    Exit Function
EH:
    Set m_oRowset = Nothing
    frBuildFindCondition = ComError(FUNC_NAME)
End Function

'--- IViewChapter

Friend Function frGetSpecification(ByVal lIidPtr As LongPtr, ByVal lRowsetPtr As LongPtr) As Long
    If lRowsetPtr = NULL_PTR Then
        frGetSpecification = E_INVALIDARG
        Exit Function
    End If
    frGetSpecification = m_oRowset.frQueryInterface(lIidPtr, lRowsetPtr)
End Function

Friend Function frOpenViewChapter(ByVal hSource As LongPtr, ByVal lChapterPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frOpenViewChapter"

    On Error GoTo EH
    If m_bHasMatch Then
        m_oRowset.frRefreshFts
    End If
    frOpenViewChapter = m_oRowset.frOpenChapter(m_sWhere, m_aParams, m_lParamCount, m_sOrderBy, hSource, frGetSpec(), lChapterPtr)
    Exit Function
EH:
    frOpenViewChapter = ComError(FUNC_NAME)
End Function

'--- IViewFilter

'--- criteria rows are OR'ed, the bindings of a row AND'ed, criteria data has one accessor row per criteria row
Friend Function frSetFilter(ByVal hAccessor As LongPtr, ByVal lRows As LongPtr, ByVal lOpsPtr As LongPtr, ByVal lDataPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frSetFilter"
    Dim lBindCount      As Long
    Dim lRowSize        As LongPtr
    Dim uBinding        As DBBINDING
    Dim lBindingSize    As Long
    Dim baBindings()    As Byte
    Dim aOps()          As Long
    Dim aValues()       As Variant
    Dim aParams()       As Variant
    Dim lIdx            As Long
    Dim lRow            As Long
    Dim sRow            As String
    Dim lItem           As Long
    Dim lStatus         As Long
    Dim lParamCount     As Long
    Dim bHasMatch       As Boolean
    Dim sExpr           As String
    Dim sWhere          As String

    On Error GoTo EH
    If lRows = 0 Then
        m_lFilterRows = 0
        m_lFilterBindCount = 0
        m_sWhere = vbNullString
        m_lParamCount = 0
        m_bHasMatch = False
        Exit Function
    End If
    If Not m_oAccessors.frIsValid(hAccessor) Then
        frSetFilter = DB_E_BADACCESSORHANDLE
        Exit Function
    End If
    If (m_oAccessors.frFlags(hAccessor) And DBACCESSOR_ROWDATA) = 0 Then
        frSetFilter = DB_E_BADACCESSORTYPE
        Exit Function
    End If
    If lOpsPtr = NULL_PTR Or lDataPtr = NULL_PTR Then
        frSetFilter = E_INVALIDARG
        Exit Function
    End If
    lBindCount = m_oAccessors.frBindingCount(hAccessor)
    lRowSize = m_oAccessors.frRowSize(hAccessor)
    '--- rows of criteria are cbRowSize apart, ADO passes 0 on an accessor it rebuilt for longer values of a long column
    '--- and lays the data out by the previous one
    If lRows > 1 And lRowSize = 0 Then
        frSetFilter = E_INVALIDARG
        Exit Function
    End If
    lBindingSize = LenB(uBinding)
    ReDim baBindings(0 To lBindCount * lBindingSize) As Byte
    ReDim aOps(0 To lRows * lBindCount) As Long
    ReDim aValues(0 To lRows * lBindCount) As Variant
    ReDim aParams(0 To lRows * lBindCount) As Variant

    For lIdx = 0 To lBindCount - 1
        m_oAccessors.frGetBinding hAccessor, lIdx, uBinding
        Call CopyMemory(baBindings(lIdx * lBindingSize), uBinding, lBindingSize)
    Next
    For lRow = 0 To lRows - 1
        sRow = vbNullString
        For lIdx = 0 To lBindCount - 1
            m_oAccessors.frGetBinding hAccessor, lIdx, uBinding
            lItem = lRow * lBindCount + lIdx
            aOps(lItem) = PeekLong(lOpsPtr + lItem * 4)
            If (aOps(lItem) And Not DBCOMPAREOPS_MODIFIERS) <> DBCOMPAREOPS_IGNORE Then
                lStatus = GetBindingValue(uBinding, lDataPtr + lRow * lRowSize, aValues(lItem))
                If lStatus <> DBSTATUS_S_OK Then
                    frSetFilter = DB_E_ERRORSOCCURRED
                    Exit Function
                End If
                frSetFilter = pvBuildCondition(uBinding.iOrdinal, aOps(lItem), aValues(lItem), aParams, lParamCount, bHasMatch, sExpr)
                If frSetFilter < 0 Then
                    Exit Function
                End If
                sRow = sRow & IIf(LenB(sRow) <> 0, " AND ", vbNullString) & sExpr
            End If
        Next
        If LenB(sRow) = 0 Then
            sRow = "1"
        End If
        sWhere = sWhere & IIf(lRow > 0, " OR ", vbNullString) & "(" & sRow & ")"
    Next
    If TraceEnabled() Then
        TraceLog "    filter " & sWhere & pvTraceParams(aParams, lParamCount)
    End If
    m_lFilterRows = lRows
    m_lFilterBindCount = lBindCount
    m_baFilterBindings = baBindings
    m_aFilterOps = aOps
    m_aFilterValues = aValues
    m_sWhere = sWhere
    m_aParams = aParams
    m_lParamCount = lParamCount
    m_bHasMatch = bHasMatch
    Exit Function
EH:
    frSetFilter = ComError(FUNC_NAME)
End Function

Friend Function frGetFilterBindings(ByVal lCountPtr As LongPtr, ByVal lBindingsPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetFilterBindings"
    Dim lSize           As Long
    Dim lOutPtr         As LongPtr

    On Error GoTo EH
    If lCountPtr = NULL_PTR Or lBindingsPtr = NULL_PTR Then
        frGetFilterBindings = E_INVALIDARG
        Exit Function
    End If
    If m_lFilterBindCount > 0 Then
        lSize = UBound(m_baFilterBindings)
        lOutPtr = AllocMem(lSize)
        Call CopyMemory(ByVal lOutPtr, m_baFilterBindings(0), lSize)
    End If
    Call PokePtr(lCountPtr, m_lFilterBindCount)
    Call PokePtr(lBindingsPtr, lOutPtr)
    Exit Function
EH:
    frGetFilterBindings = ComError(FUNC_NAME)
End Function

'--- criteria data goes to the bindings of hAccessor by ordinal, columns without criteria get DBCOMPAREOPS_IGNORE
Friend Function frGetFilter(ByVal hAccessor As LongPtr, ByVal lRowsPtr As LongPtr, ByVal lOpsPtr As LongPtr, ByVal lDataPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetFilter"
    Dim lBindCount      As Long
    Dim lRowSize        As LongPtr
    Dim lOutPtr         As LongPtr
    Dim lRow            As Long
    Dim lIdx            As Long
    Dim uBinding        As DBBINDING
    Dim lItem           As Long
    Dim lOp             As Long
    Dim lStatus         As Long
    Dim lJdx            As Long

    On Error GoTo EH
    If lRowsPtr = NULL_PTR Or lOpsPtr = NULL_PTR Then
        frGetFilter = E_INVALIDARG
        Exit Function
    End If
    Call PokePtr(lRowsPtr, NULL_PTR)
    Call PokePtr(lOpsPtr, NULL_PTR)
    If Not m_oAccessors.frIsValid(hAccessor) Then
        frGetFilter = DB_E_BADACCESSORHANDLE
        Exit Function
    End If
    lBindCount = m_oAccessors.frBindingCount(hAccessor)
    If m_lFilterRows = 0 Or lBindCount = 0 Then
        Exit Function
    End If
    If lDataPtr = NULL_PTR Then
        frGetFilter = E_INVALIDARG
        Exit Function
    End If
    lRowSize = m_oAccessors.frRowSize(hAccessor)
    lOutPtr = AllocMem(m_lFilterRows * lBindCount * 4)
    For lRow = 0 To m_lFilterRows - 1
        For lIdx = 0 To lBindCount - 1
            m_oAccessors.frGetBinding hAccessor, lIdx, uBinding
            lItem = pvFindFilterItem(lRow, uBinding.iOrdinal)
            lOp = DBCOMPAREOPS_IGNORE
            If lItem >= 0 Then
                lOp = m_aFilterOps(lItem)
                lStatus = SetBindingValue(uBinding, lDataPtr + lRow * lRowSize, m_aFilterValues(lItem))
            End If
            lJdx = lRow * lBindCount + lIdx
            Call PokeLong(lOutPtr + lJdx * 4, lOp)
        Next
    Next
    Call PokePtr(lRowsPtr, m_lFilterRows)
    Call PokePtr(lOpsPtr, lOutPtr)
    Exit Function
EH:
    frGetFilter = ComError(FUNC_NAME)
End Function

'--- IViewSort

Friend Function frSetSortOrder(ByVal lCount As LongPtr, ByVal lColumnsPtr As LongPtr, ByVal lOrdersPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frSetSortOrder"
    Dim aColumns()      As Long
    Dim aOrders()       As Long
    Dim lIdx            As Long
    Dim sOrderBy        As String

    On Error GoTo EH
    If lCount > 0 And (lColumnsPtr = NULL_PTR Or lOrdersPtr = NULL_PTR) Then
        frSetSortOrder = E_INVALIDARG
        Exit Function
    End If
    ReDim aColumns(0 To lCount) As Long
    ReDim aOrders(0 To lCount) As Long
    For lIdx = 0 To lCount - 1
        aColumns(lIdx) = PeekPtr(lColumnsPtr + lIdx * PTR_SIZE)
        aOrders(lIdx) = PeekLong(lOrdersPtr + lIdx * 4)
        If aColumns(lIdx) < 1 Or aColumns(lIdx) > UBound(m_aColumnTypes) Then
            frSetSortOrder = DB_E_BADORDINAL
            Exit Function
        End If
        If aOrders(lIdx) <> DBSORT_ASCENDING And aOrders(lIdx) <> DBSORT_DESCENDING Then
            frSetSortOrder = E_INVALIDARG
            Exit Function
        End If
        sOrderBy = sOrderBy & IIf(lIdx > 0, ", ", vbNullString) & pvGetSortExpr(aColumns(lIdx)) & IIf(aOrders(lIdx) = DBSORT_DESCENDING, " DESC", vbNullString)
    Next
    If TraceEnabled() Then
        TraceLog "    sort " & sOrderBy
    End If
    m_lSortCount = lCount
    m_aSortColumns = aColumns
    m_aSortOrders = aOrders
    m_sOrderBy = sOrderBy
    Exit Function
EH:
    frSetSortOrder = ComError(FUNC_NAME)
End Function

Friend Function frGetSortOrder(ByVal lCountPtr As LongPtr, ByVal lColumnsPtr As LongPtr, ByVal lOrdersPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetSortOrder"
    Dim lColumnsOutPtr  As LongPtr
    Dim lOrdersOutPtr   As LongPtr
    Dim lIdx            As Long

    On Error GoTo EH
    If lCountPtr = NULL_PTR Or lColumnsPtr = NULL_PTR Or lOrdersPtr = NULL_PTR Then
        frGetSortOrder = E_INVALIDARG
        Exit Function
    End If
    If m_lSortCount > 0 Then
        lColumnsOutPtr = AllocMem(m_lSortCount * PTR_SIZE)
        lOrdersOutPtr = AllocMem(m_lSortCount * 4)
        For lIdx = 0 To m_lSortCount - 1
            Call PokePtr(lColumnsOutPtr + lIdx * PTR_SIZE, m_aSortColumns(lIdx))
            Call PokeLong(lOrdersOutPtr + lIdx * 4, m_aSortOrders(lIdx))
        Next
    End If
    Call PokePtr(lCountPtr, m_lSortCount)
    Call PokePtr(lColumnsPtr, lColumnsOutPtr)
    Call PokePtr(lOrdersPtr, lOrdersOutPtr)
    Exit Function
EH:
    frGetSortOrder = ComError(FUNC_NAME)
End Function

'--- IAccessor

Friend Function frCreateAccessor(ByVal lFlags As Long, ByVal lBindCount As LongPtr, ByVal lBindingsPtr As LongPtr, ByVal lRowSize As LongPtr, ByVal lAccessorPtr As LongPtr, ByVal lStatusPtr As LongPtr) As Long
    frCreateAccessor = m_oAccessors.frCreateAccessor(lFlags, lBindCount, lBindingsPtr, lRowSize, lAccessorPtr, lStatusPtr, m_aColumnTypes, True, False)
End Function

'--- IColumnsInfo

Friend Function frGetColumnInfo(ByVal lCountPtr As LongPtr, ByVal lInfoPtr As LongPtr, ByVal lStringsBufferPtr As LongPtr) As Long
    frGetColumnInfo = m_oRowset.frGetColumnInfo(lCountPtr, lInfoPtr, lStringsBufferPtr)
End Function

Friend Function frMapColumnIDs(ByVal lCount As LongPtr, ByVal lColumnIdsPtr As LongPtr, ByVal lColumnsPtr As LongPtr) As Long
    frMapColumnIDs = m_oRowset.frMapColumnIDs(lCount, lColumnIdsPtr, lColumnsPtr)
End Function

'--- SQL condition for one criteria binding, empty for DBCOMPAREOPS_IGNORE, values become parameters,
'--- bHasMatch is set by 'MATCH(query)' criteria, 'GLOB(pattern|pattern)' criteria become GLOBs with wildcards,
'--- 'REGEXP(pattern)' ones REGEXP
Private Function pvBuildCondition(ByVal lOrdinal As Long, ByVal lOp As Long, vValue As Variant, aParams() As Variant, lParamCount As Long, _
            bHasMatch As Boolean, sExpr As String) As Long
    Dim lBaseOp         As Long
    Dim sColumn         As String
    Dim bCaseSensitive  As Boolean
    Dim bText           As Boolean
    Dim bGuid           As Boolean
    Dim sPattern        As String
    Dim aOrdinals()     As Long
    Dim lCount          As Long
    Dim sParam          As String
    Dim vAlts           As Variant
    Dim vAlt            As Variant
    Dim uGuid           As VBGUID

    sExpr = vbNullString
    lBaseOp = lOp And Not DBCOMPAREOPS_MODIFIERS
    If lBaseOp = DBCOMPAREOPS_IGNORE Then
        Exit Function
    End If
    If lOrdinal < 1 Or lOrdinal > UBound(m_aColumnTypes) Then
        pvBuildCondition = DB_E_CANTFILTER
        Exit Function
    End If
    sColumn = m_oRowset.frGetColumnExpr(lOrdinal)
    bCaseSensitive = ((lOp And DBCOMPAREOPS_CASESENSITIVE) <> 0)
    Select Case m_aColumnTypes(lOrdinal)
    Case DBTYPE_WSTR, DBTYPE_STR, DBTYPE_BSTR
        bText = True
    Case DBTYPE_GUID
        bGuid = True
    End Select
    If IsNull(vValue) Then
        Select Case lBaseOp
        Case DBCOMPAREOPS_EQ
            sExpr = sColumn & " IS NULL"
        Case DBCOMPAREOPS_NE
            sExpr = sColumn & " IS NOT NULL"
        Case DBCOMPAREOPS_LT, DBCOMPAREOPS_LE, DBCOMPAREOPS_GT, DBCOMPAREOPS_GE, DBCOMPAREOPS_BEGINSWITH, DBCOMPAREOPS_CONTAINS, _
                DBCOMPAREOPS_NOTBEGINSWITH, DBCOMPAREOPS_NOTCONTAINS
            sExpr = "0"
        Case Else
            pvBuildCondition = DB_E_BADCOMPAREOP
        End Select
        Exit Function
    End If
    If bText And (lBaseOp = DBCOMPAREOPS_EQ Or lBaseOp = DBCOMPAREOPS_NE) And VarType(vValue) = vbString Then
        If Left$(vValue, Len(STR_MATCH_PREFIX)) = STR_MATCH_PREFIX And Right$(vValue, Len(STR_MARKER_SUFFIX)) = STR_MARKER_SUFFIX Then
            sPattern = Mid$(vValue, Len(STR_MATCH_PREFIX) + 1, Len(vValue) - Len(STR_MATCH_PREFIX) - Len(STR_MARKER_SUFFIX))
            lCount = pvParseMatchColumns(lOrdinal, sPattern, aOrdinals)
            If lCount = 0 Then
                pvBuildCondition = DB_E_CANTFILTER
                Exit Function
            End If
            sParam = pvAddParam(sPattern, aParams, lParamCount)
            sExpr = m_oRowset.frGetMatchExpr(aOrdinals, lCount, sPattern, sParam)
            aParams(lParamCount - 1) = sPattern
            bHasMatch = True
            If lBaseOp = DBCOMPAREOPS_NE Then
                sExpr = "NOT (" & sExpr & ")"
            End If
            Exit Function
        End If
        If Left$(vValue, Len(STR_GLOB_PREFIX)) = STR_GLOB_PREFIX And Right$(vValue, Len(STR_MARKER_SUFFIX)) = STR_MARKER_SUFFIX Then
            sPattern = Mid$(vValue, Len(STR_GLOB_PREFIX) + 1, Len(vValue) - Len(STR_GLOB_PREFIX) - Len(STR_MARKER_SUFFIX))
            vAlts = Split(sPattern, STR_GLOB_SEPARATOR)
            If UBound(vAlts) < 0 Then
                vAlts = Array(vbNullString)
            End If
            For Each vAlt In vAlts
                sParam = pvAddParam(pvGetGlobPattern(CStr(vAlt), CaseSensitive:=bCaseSensitive, Wildcards:=True), aParams, lParamCount)
                sExpr = sExpr & IIf(LenB(sExpr) <> 0, " OR ", vbNullString) & sColumn & " GLOB " & sParam
            Next
            If UBound(vAlts) > 0 Then
                sExpr = "(" & sExpr & ")"
            End If
            If lBaseOp = DBCOMPAREOPS_NE Then
                sExpr = "NOT (" & sExpr & ")"
            End If
            Exit Function
        End If
        If Left$(vValue, Len(STR_REGEXP_PREFIX)) = STR_REGEXP_PREFIX And Right$(vValue, Len(STR_MARKER_SUFFIX)) = STR_MARKER_SUFFIX Then
            sPattern = Mid$(vValue, Len(STR_REGEXP_PREFIX) + 1, Len(vValue) - Len(STR_REGEXP_PREFIX) - Len(STR_MARKER_SUFFIX))
            sExpr = sColumn & " REGEXP " & pvAddParam(sPattern, aParams, lParamCount)
            If lBaseOp = DBCOMPAREOPS_NE Then
                sExpr = "NOT (" & sExpr & ")"
            End If
            Exit Function
        End If
    End If
    Select Case lBaseOp
    Case DBCOMPAREOPS_LT, DBCOMPAREOPS_LE, DBCOMPAREOPS_EQ, DBCOMPAREOPS_GE, DBCOMPAREOPS_GT, DBCOMPAREOPS_NE
        If bGuid Then
            If Not TryParseGuid(CStr(vValue), uGuid) Then
                pvBuildCondition = DB_E_CANTFILTER
                Exit Function
            End If
            '--- equality also finds the GUID text of older databases
            If lBaseOp = DBCOMPAREOPS_EQ Or lBaseOp = DBCOMPAREOPS_NE Then
                sExpr = sColumn & " IN (" & pvAddParam(GuidToArray(uGuid), aParams, lParamCount) & ", " & _
                    pvAddParam(GuidToString(uGuid), aParams, lParamCount) & ")"
            Else
                sExpr = sColumn & Choose(lBaseOp + 1, " < ", " <= ", vbNullString, " >= ", " > ") & _
                    pvAddParam(GetColumnBindValue(GuidToString(uGuid), DBTYPE_GUID, m_oRowset.frValueFlags), aParams, lParamCount)
            End If
        ElseIf bText And Not bCaseSensitive Then
            sExpr = STR_SORTKEY_FUNCTION & "(" & sColumn & ")" & Choose(lBaseOp + 1, " < ", " <= ", " = ", " >= ", " > ", vbNullString, vbNullString, " = ") & _
                STR_SORTKEY_FUNCTION & "(" & pvAddParam(vValue, aParams, lParamCount) & ")"
        ElseIf pvIsVariantNumber(vValue, lOrdinal) Then
            '--- number text equals both the number and the text itself
            If lBaseOp = DBCOMPAREOPS_EQ Or lBaseOp = DBCOMPAREOPS_NE Then
                sExpr = sColumn & " IN (" & pvAddParam(ParseNumberText(CStr(vValue)), aParams, lParamCount) & ", " & pvAddParam(vValue, aParams, lParamCount) & ")"
            Else
                sExpr = sColumn & Choose(lBaseOp + 1, " < ", " <= ", vbNullString, " >= ", " > ") & pvAddParam(ParseNumberText(CStr(vValue)), aParams, lParamCount)
            End If
        Else
            sExpr = sColumn & Choose(lBaseOp + 1, " < ", " <= ", " = ", " >= ", " > ", vbNullString, vbNullString, " = ") & pvAddParam(GetColumnBindValue(vValue, m_aColumnTypes(lOrdinal), m_oRowset.frValueFlags), aParams, lParamCount)
        End If
    Case DBCOMPAREOPS_BEGINSWITH, DBCOMPAREOPS_NOTBEGINSWITH
        sPattern = pvGetGlobPattern(CStr(vValue), CaseSensitive:=bCaseSensitive And Not bGuid) & "*"
        sExpr = pvGetGlobExpr(sColumn, bGuid) & " GLOB " & pvAddParam(sPattern, aParams, lParamCount)
    Case DBCOMPAREOPS_CONTAINS, DBCOMPAREOPS_NOTCONTAINS
        sPattern = "*" & pvGetGlobPattern(CStr(vValue), CaseSensitive:=bCaseSensitive And Not bGuid) & "*"
        sExpr = pvGetGlobExpr(sColumn, bGuid) & " GLOB " & pvAddParam(sPattern, aParams, lParamCount)
    Case Else
        pvBuildCondition = DB_E_BADCOMPAREOP
        Exit Function
    End Select
    Select Case lBaseOp
    Case DBCOMPAREOPS_NE, DBCOMPAREOPS_NOTBEGINSWITH, DBCOMPAREOPS_NOTCONTAINS
        sExpr = "NOT (" & sExpr & ")"
    End Select
End Function

'--- the columns of an FTS query starting with *: (all text columns), {Name Code}: (these) or Column: (an existing one), else
'--- column lOrdinal, the prefix is removed from sQuery, 0 when a listed column is unknown or not a text column
Private Function pvParseMatchColumns(ByVal lOrdinal As Long, sQuery As String, aOrdinals() As Long) As Long
    Dim sText           As String
    Dim lColon          As Long
    Dim sSpec           As String
    Dim lIdx            As Long
    Dim vName           As Variant
    Dim lFound          As Long

    ReDim aOrdinals(0 To UBound(m_aColumnTypes)) As Long
    sText = LTrim$(sQuery)
    lColon = InStr(sText, ":")
    If Left$(sText, 1) = "{" Then
        lColon = InStr(InStr(sText, "}") + 1, sText, ":")
    End If
    If lColon > 1 Then
        sSpec = Trim$(Left$(sText, lColon - 1))
    End If
    If sSpec = STR_MATCH_ALL Then
        For lIdx = 1 To UBound(m_aColumnTypes)
            If pvIsTextColumn(lIdx) Then
                aOrdinals(pvParseMatchColumns) = lIdx
                pvParseMatchColumns = pvParseMatchColumns + 1
            End If
        Next
    ElseIf Left$(sSpec, 1) = "{" And Right$(sSpec, 1) = "}" Then
        For Each vName In Split(Replace(Mid$(sSpec, 2, Len(sSpec) - 2), ",", " "), " ")
            If LenB(vName) <> 0 Then
                lFound = m_oRowset.frFindColumn(pvUnquoteName(CStr(vName)))
                If Not pvIsTextColumn(lFound) Then
                    pvParseMatchColumns = 0
                    Exit Function
                End If
                aOrdinals(pvParseMatchColumns) = lFound
                pvParseMatchColumns = pvParseMatchColumns + 1
            End If
        Next
    ElseIf LenB(sSpec) <> 0 And InStr(sSpec, " ") = 0 Then
        lFound = m_oRowset.frFindColumn(pvUnquoteName(sSpec))
        If lFound = 0 Then
            lColon = 0
        ElseIf pvIsTextColumn(lFound) Then
            aOrdinals(0) = lFound
            pvParseMatchColumns = 1
        End If
    Else
        lColon = 0
    End If
    If lColon = 0 Then
        aOrdinals(0) = lOrdinal
        pvParseMatchColumns = 1
    Else
        sQuery = Mid$(sText, lColon + 1)
    End If
End Function

'--- a column name without its [] or "" quotes
Private Function pvUnquoteName(sName As String) As String
    pvUnquoteName = sName
    If Len(sName) >= 2 Then
        If (Left$(sName, 1) = "[" And Right$(sName, 1) = "]") Or (Left$(sName, 1) = """" And Right$(sName, 1) = """") Then
            pvUnquoteName = Mid$(sName, 2, Len(sName) - 2)
        End If
    End If
End Function

Private Function pvIsTextColumn(ByVal lOrdinal As Long) As Boolean
    pvIsTextColumn = m_oRowset.frIsFullTextColumn(lOrdinal)
End Function

Private Function pvAddParam(vValue As Variant, aParams() As Variant, lParamCount As Long) As String
    aParams(lParamCount) = vValue
    lParamCount = lParamCount + 1
    pvAddParam = "?" & lParamCount
End Function

'--- GLOB pattern matching sText literally (but * and ? with Wildcards), a letter becomes a [Xx] class unless CaseSensitive
Private Function pvGetGlobPattern(sText As String, ByVal CaseSensitive As Boolean, Optional ByVal Wildcards As Boolean) As String
    Dim lIdx            As Long
    Dim sChar           As String
    Dim sUpper          As String
    Dim sLower          As String

    For lIdx = 1 To Len(sText)
        sChar = Mid$(sText, lIdx, 1)
        Select Case sChar
        Case "*", "?"
            If Wildcards Then
                pvGetGlobPattern = pvGetGlobPattern & sChar
            Else
                pvGetGlobPattern = pvGetGlobPattern & "[" & sChar & "]"
            End If
        Case "["
            pvGetGlobPattern = pvGetGlobPattern & "[" & sChar & "]"
        Case Else
            sUpper = UCase$(sChar)
            sLower = LCase$(sChar)
            If CaseSensitive Or sUpper = sLower Then
                pvGetGlobPattern = pvGetGlobPattern & sChar
            Else
                pvGetGlobPattern = pvGetGlobPattern & "[" & sUpper & sLower & "]"
            End If
        End Select
    Next
End Function

'--- GUID columns match LIKE patterns on their {XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX} text
Private Function pvGetGlobExpr(sColumn As String, ByVal bGuid As Boolean) As String
    If bGuid Then
        pvGetGlobExpr = STR_GUID_STR_FUNCTION & "(" & sColumn & ")"
    Else
        pvGetGlobExpr = sColumn
    End If
End Function

'--- number text compared with a variant column, ADO passes the literals of variant columns as text
Private Function pvIsVariantNumber(vValue As Variant, ByVal lOrdinal As Long) As Boolean
    If m_aColumnTypes(lOrdinal) = DBTYPE_VARIANT And VarType(vValue) = vbString Then
        pvIsVariantNumber = Not IsNull(ParseNumberText(CStr(vValue)))
    End If
End Function

'--- text sorts by the sort key of ADO's client cursor
Private Function pvGetSortExpr(ByVal lOrdinal As Long) As String
    pvGetSortExpr = m_oRowset.frGetColumnExpr(lOrdinal)
    Select Case m_aColumnTypes(lOrdinal)
    Case DBTYPE_WSTR, DBTYPE_STR, DBTYPE_BSTR
        pvGetSortExpr = STR_SORTKEY_FUNCTION & "(" & pvGetSortExpr & ")"
    End Select
End Function

'--- index of the criteria value for column lOrdinal in criteria row lRow, -1 when there is none
Private Function pvFindFilterItem(ByVal lRow As Long, ByVal lOrdinal As Long) As Long
    Dim uBinding        As DBBINDING
    Dim lBindingSize    As Long
    Dim lIdx            As Long

    lBindingSize = LenB(uBinding)
    For lIdx = 0 To m_lFilterBindCount - 1
        Call CopyMemory(uBinding, m_baFilterBindings(lIdx * lBindingSize), lBindingSize)
        If uBinding.iOrdinal = lOrdinal Then
            pvFindFilterItem = lRow * m_lFilterBindCount + lIdx
            Exit Function
        End If
    Next
    pvFindFilterItem = -1
End Function

Private Function pvTraceParams(aParams() As Variant, ByVal lParamCount As Long) As String
    Dim lIdx            As Long

    For lIdx = 0 To lParamCount - 1
        pvTraceParams = pvTraceParams & IIf(lIdx > 0, ", ", " [") & "?" & lIdx + 1 & "=" & aParams(lIdx)
    Next
    If lParamCount > 0 Then
        pvTraceParams = pvTraceParams & "]"
    End If
End Function

'=========================================================================
' Base class events
'=========================================================================

Private Sub Class_Initialize()
    m_lHeaderPtr = ComCreateObject(ObjPtr(Me), Array(ucsIfcViewChapter, ucsIfcViewFilter, ucsIfcViewSort, ucsIfcViewAccessor, ucsIfcViewColumnsInfo, _
        ucsIfcSupportErrorInfo))
End Sub

Private Sub Class_Terminate()
    ComDestroyObject m_lHeaderPtr
End Sub
