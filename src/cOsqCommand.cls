VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cOsqCommand"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=========================================================================
'
' OledbSqlite
' OLE DB command object: executes SQL text, binds parameters by ordinal
'
' Execute runs the text statement by statement (prepare16_v2 with tail),
' empty statements are skipped. Rows affected is the sum of changes() of
' the statements that changed total_changes(). The last statement returns
' its rows as a forward-only rowset over the stepped statement or, when the
' command properties ask for scrolling or bookmarks, as a read-only keyset
' over a snapshot of the rows in temp. riid IID_NULL discards the rows.
'
' A parameter named in SetParameterInfo binds to the same name in the text
' (@x, :x, $x, prefix optional), else by position, with ? numbered across
' all statements. GetParameterInfo without SetParameterInfo reports the
' count and names SQLite finds, typed DBTYPE_VARIANT. GUID parameters bind
' as the 16-byte blobs of GUID columns. "SELECT @@IDENTITY" of ADO's cursor
' engine becomes SELECT last_insert_rowid(). Prepare only checks syntax.
' DBPROP_COMMANDTIMEOUT limits Execute (snapshots of scrolling rowsets
' included) through SqliteSetTimeout: past it the statement is interrupted
' and Execute fails with DB_E_ABORTLIMITREACHED, "Query timeout expired".
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "cOsqCommand"

'=========================================================================
' Constants and member variables
'=========================================================================

Private Type UcsOsqParamInfo
    Name                        As String
    TypeName                    As String
    Size                        As LongPtr
    Flags                       As Long
    Precision                   As Byte
    Scale                       As Byte
End Type

Private m_lHeaderPtr                As LongPtr
Private m_oSession                  As cOsqSession
Private m_oProps                    As cOsqProperties
Private m_oAccessors                As cOsqAccessors
Private m_sText                     As String
Private m_uDialect                  As VBGUID
Private m_bPrepared                 As Boolean
Private m_aParams()                 As UcsOsqParamInfo
Private m_lParamCount               As Long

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

Friend Sub frInit(oSession As cOsqSession)
    Set m_oSession = oSession
End Sub

Friend Function frQueryInterface(ByVal lIidPtr As LongPtr, ByVal lObjectPtr As LongPtr) As Long
    frQueryInterface = ComQueryInterface(m_lHeaderPtr, lIidPtr, lObjectPtr)
End Function

'--- ICommand

Friend Function frCancel() As Long
    frCancel = S_OK
End Function

Friend Function frExecute(ByVal lUnkOuterPtr As LongPtr, ByVal lIidPtr As LongPtr, ByVal lParamsPtr As LongPtr, ByVal lRowsAffectedPtr As LongPtr, ByVal lRowsetPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frExecute"
    Dim uParams         As DBPARAMS
    Dim uIid            As VBGUID
    Dim uNullIid        As VBGUID
    Dim bWantRows       As Boolean
    Dim lSetIdx         As Long
    Dim dblAffected     As Double
    Dim oRowset         As cOsqRowset

    On Error GoTo EH
    If lRowsetPtr <> NULL_PTR Then
        Call PokePtr(lRowsetPtr, NULL_PTR)
    End If
    If lRowsAffectedPtr <> NULL_PTR Then
        Call PokePtr(lRowsAffectedPtr, -1)
    End If
    If lUnkOuterPtr <> 0 Then
        frExecute = DB_E_NOAGGREGATION
        Exit Function
    End If
    If LenB(m_sText) = 0 Then
        frExecute = DB_E_NOCOMMAND
        Exit Function
    End If
    If lParamsPtr <> NULL_PTR Then
        Call CopyMemory(uParams, ByVal lParamsPtr, LenB(uParams))
        If uParams.cParamSets > 0 Then
            If uParams.pData = 0 Or Not m_oAccessors.frIsValid(uParams.hAccessor) Then
                frExecute = IIf(uParams.pData = 0, E_INVALIDARG, DB_E_BADACCESSORHANDLE)
                Exit Function
            End If
            If (m_oAccessors.frFlags(uParams.hAccessor) And DBACCESSOR_PARAMETERDATA) = 0 Then
                frExecute = DB_E_BADACCESSORTYPE
                Exit Function
            End If
        End If
    End If
    '--- riid IID_NULL means the consumer discards any results
    uIid = GuidFromPtr(lIidPtr)
    bWantRows = (lRowsetPtr <> NULL_PTR And Not IsEqualGuid(uIid, uNullIid))
    '--- ADO sets the timeout from cn.CommandTimeout or cmd.CommandTimeout, the statements of a forward-only rowset step later without it
    SqliteSetTimeout m_oSession.frDbHandle, m_oProps.frValue(ucsPsRowset, DBPROP_COMMANDTIMEOUT)
    '--- every parameter set runs the whole text
    For lSetIdx = 0 To IIf(uParams.cParamSets > 1, uParams.cParamSets - 1, 0)
        dblAffected = dblAffected + pvExecuteText(uParams, lSetIdx, bWantRows, oRowset)
    Next
    SqliteSetTimeout m_oSession.frDbHandle, 0
    If lRowsAffectedPtr <> NULL_PTR And (oRowset Is Nothing Or dblAffected <> 0) Then
        Call PokePtr(lRowsAffectedPtr, dblAffected)
    End If
    m_bPrepared = True
    If Not oRowset Is Nothing Then
        frExecute = oRowset.frQueryInterface(lIidPtr, lRowsetPtr)
    End If
    Exit Function
EH:
    frExecute = ComError(FUNC_NAME)
    SqliteSetTimeout m_oSession.frDbHandle, 0
End Function

Friend Function frGetDBSession(ByVal lIidPtr As LongPtr, ByVal lSessionPtr As LongPtr) As Long
    If lSessionPtr = NULL_PTR Then
        frGetDBSession = E_INVALIDARG
        Exit Function
    End If
    frGetDBSession = m_oSession.frQueryInterface(lIidPtr, lSessionPtr)
End Function

'--- ICommandText

Friend Function frGetCommandText(ByVal lDialectPtr As LongPtr, ByVal lTextPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetCommandText"

    On Error GoTo EH
    If lTextPtr = NULL_PTR Then
        frGetCommandText = E_INVALIDARG
        Exit Function
    End If
    Call PokePtr(lTextPtr, NULL_PTR)
    If LenB(m_sText) = 0 Then
        frGetCommandText = DB_E_NOCOMMAND
        Exit Function
    End If
    If lDialectPtr <> NULL_PTR Then
        Call CopyMemory(ByVal lDialectPtr, m_uDialect, 16)
    End If
    Call PokePtr(lTextPtr, AllocWStr(m_sText))
    Exit Function
EH:
    frGetCommandText = ComError(FUNC_NAME)
End Function

Friend Function frSetCommandText(ByVal lDialectPtr As LongPtr, ByVal lTextPtr As LongPtr) As Long
    m_sText = ToString(lTextPtr)
    '--- the cursor engine asks for the rowid of a new row the SQL Server way
    If StrComp(Trim$(m_sText), "SELECT @@IDENTITY", vbTextCompare) = 0 Then
        m_sText = "SELECT last_insert_rowid() AS ""@@IDENTITY"""
    End If
    If lDialectPtr <> NULL_PTR Then
        m_uDialect = GuidFromPtr(lDialectPtr)
    Else
        m_uDialect = GuidFromString(STR_DBGUID_DEFAULT)
    End If
    m_bPrepared = False
End Function

'--- ICommandProperties

Friend Function frGetProperties(ByVal lIdSetCount As Long, ByVal lIdSetsPtr As LongPtr, ByVal lSetCountPtr As LongPtr, ByVal lSetsPtr As LongPtr) As Long
    frGetProperties = m_oProps.frGetProperties(lIdSetCount, lIdSetsPtr, lSetCountPtr, lSetsPtr, ucsPsmRowset Or ucsPsmOsqRowset)
End Function

Friend Function frSetProperties(ByVal lSetCount As Long, ByVal lSetsPtr As LongPtr) As Long
    frSetProperties = m_oProps.frSetProperties(lSetCount, lSetsPtr, ucsPsmRowset Or ucsPsmOsqRowset)
End Function

'--- ICommandWithParameters

Friend Function frGetParameterInfo(ByVal lCountPtr As LongPtr, ByVal lInfoPtr As LongPtr, ByVal lNamesBufferPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetParameterInfo"
    Dim lCount          As Long
    Dim aNames()        As String
    Dim lIdx            As Long
    Dim sBuffer         As String
    Dim aOffset()       As Long
    Dim lBufferPtr      As LongPtr
    Dim uInfo           As DBPARAMINFO
    Dim lInfoSize       As Long
    Dim lOutPtr         As LongPtr

    On Error GoTo EH
    If lCountPtr = NULL_PTR Or lInfoPtr = NULL_PTR Then
        frGetParameterInfo = E_INVALIDARG
        Exit Function
    End If
    Call PokePtr(lCountPtr, NULL_PTR)
    Call PokePtr(lInfoPtr, NULL_PTR)
    If lNamesBufferPtr <> NULL_PTR Then
        Call PokePtr(lNamesBufferPtr, NULL_PTR)
    End If
    If LenB(m_sText) = 0 Then
        frGetParameterInfo = DB_E_NOCOMMAND
        Exit Function
    End If
    '--- parameter info set by the consumer wins, else ask SQLite for the count and names
    If m_lParamCount > 0 Then
        lCount = m_lParamCount
        ReDim aNames(0 To lCount - 1) As String
        For lIdx = 0 To lCount - 1
            aNames(lIdx) = m_aParams(lIdx).Name
        Next
    Else
        lCount = pvGetStatementParams(aNames)
    End If
    If lCount = 0 Then
        Exit Function
    End If
    ReDim aOffset(0 To lCount - 1) As Long
    For lIdx = 0 To lCount - 1
        aOffset(lIdx) = -1
        If LenB(aNames(lIdx)) <> 0 Then
            aOffset(lIdx) = Len(sBuffer)
            sBuffer = sBuffer & aNames(lIdx) & vbNullChar
        End If
    Next
    If LenB(sBuffer) <> 0 And lNamesBufferPtr <> NULL_PTR Then
        lBufferPtr = AllocWStr(sBuffer)
    End If
    lInfoSize = LenB(uInfo)
    lOutPtr = AllocMem(lCount * lInfoSize)
    For lIdx = 0 To lCount - 1
        uInfo.iOrdinal = lIdx + 1
        uInfo.pwszName = 0
        If lBufferPtr <> NULL_PTR And aOffset(lIdx) >= 0 Then
            uInfo.pwszName = lBufferPtr + aOffset(lIdx) * 2
        End If
        If m_lParamCount > 0 Then
            With m_aParams(lIdx)
                uInfo.dwFlags = .Flags
                uInfo.ulParamSize = .Size
                uInfo.wType = GetTypeFromName(.TypeName)
                uInfo.bPrecision = .Precision
                uInfo.bScale = .Scale
            End With
        Else
            uInfo.dwFlags = DBPARAMFLAGS_ISINPUT Or DBPARAMFLAGS_ISNULLABLE
            uInfo.ulParamSize = -1
            uInfo.wType = DBTYPE_VARIANT
            uInfo.bPrecision = 0
            uInfo.bScale = 0
        End If
        Call CopyMemory(ByVal lOutPtr + lIdx * lInfoSize, uInfo, lInfoSize)
    Next
    Call PokePtr(lCountPtr, lCount)
    Call PokePtr(lInfoPtr, lOutPtr)
    If lNamesBufferPtr <> NULL_PTR Then
        Call PokePtr(lNamesBufferPtr, lBufferPtr)
    End If
    Exit Function
EH:
    frGetParameterInfo = ComError(FUNC_NAME)
End Function

Friend Function frMapParameterNames(ByVal lCount As LongPtr, ByVal lNamesPtr As LongPtr, ByVal lOrdinalsPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frMapParameterNames"
    Dim aNames()        As String
    Dim lParams         As Long
    Dim lIdx            As Long
    Dim sName           As String
    Dim lJdx            As Long
    Dim lOrdinal        As Long
    Dim lGood           As Long
    Dim lBad            As Long

    On Error GoTo EH
    If lCount = 0 Then
        Exit Function
    End If
    If lNamesPtr = NULL_PTR Or lOrdinalsPtr = NULL_PTR Then
        frMapParameterNames = E_INVALIDARG
        Exit Function
    End If
    If LenB(m_sText) = 0 Then
        frMapParameterNames = DB_E_NOCOMMAND
        Exit Function
    End If
    If m_lParamCount > 0 Then
        lParams = m_lParamCount
        ReDim aNames(0 To lParams - 1) As String
        For lIdx = 0 To lParams - 1
            aNames(lIdx) = m_aParams(lIdx).Name
        Next
    Else
        lParams = pvGetStatementParams(aNames)
    End If
    For lIdx = 0 To lCount - 1
        sName = ToString(PeekPtr(lNamesPtr + lIdx * PTR_SIZE))
        lOrdinal = 0
        For lJdx = 0 To lParams - 1
            If LenB(aNames(lJdx)) <> 0 Then
                If StrComp(aNames(lJdx), sName, vbTextCompare) = 0 Or StrComp(Mid$(aNames(lJdx), 2), sName, vbTextCompare) = 0 Then
                    lOrdinal = lJdx + 1
                    Exit For
                End If
            End If
        Next
        Call PokePtr(lOrdinalsPtr + lIdx * PTR_SIZE, lOrdinal)
        If lOrdinal > 0 Then
            lGood = lGood + 1
        Else
            lBad = lBad + 1
        End If
    Next
    If lBad = 0 Then
        frMapParameterNames = S_OK
    ElseIf lGood = 0 Then
        frMapParameterNames = DB_E_ERRORSOCCURRED
    Else
        frMapParameterNames = DB_S_ERRORSOCCURRED
    End If
    Exit Function
EH:
    frMapParameterNames = ComError(FUNC_NAME)
End Function

Friend Function frSetParameterInfo(ByVal lCount As LongPtr, ByVal lOrdinalsPtr As LongPtr, ByVal lBindInfoPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frSetParameterInfo"
    Dim uBindInfo       As DBPARAMBINDINFO
    Dim lBindInfoSize   As Long
    Dim lIdx            As Long
    Dim lOrdinal        As Long

    On Error GoTo EH
    If lCount = 0 Then
        Erase m_aParams
        m_lParamCount = 0
        Exit Function
    End If
    If lOrdinalsPtr = NULL_PTR Then
        frSetParameterInfo = E_INVALIDARG
        Exit Function
    End If
    If lBindInfoPtr = NULL_PTR Then
        '--- discards the info of the listed ordinals
        For lIdx = 0 To lCount - 1
            lOrdinal = PeekPtr(lOrdinalsPtr + lIdx * PTR_SIZE)
            If lOrdinal >= 1 And lOrdinal <= m_lParamCount Then
                m_aParams(lOrdinal - 1).TypeName = vbNullString
            End If
        Next
        Exit Function
    End If
    lBindInfoSize = LenB(uBindInfo)
    For lIdx = 0 To lCount - 1
        lOrdinal = PeekPtr(lOrdinalsPtr + lIdx * PTR_SIZE)
        If lOrdinal < 1 Then
            frSetParameterInfo = DB_E_BADORDINAL
            Exit Function
        End If
        If lOrdinal > m_lParamCount Then
            ReDim Preserve m_aParams(0 To lOrdinal - 1) As UcsOsqParamInfo
            m_lParamCount = lOrdinal
        End If
        Call CopyMemory(uBindInfo, ByVal lBindInfoPtr + lIdx * lBindInfoSize, lBindInfoSize)
        With m_aParams(lOrdinal - 1)
            .TypeName = ToString(uBindInfo.pwszDataSourceType)
            .Name = ToString(uBindInfo.pwszName)
            .Size = uBindInfo.ulParamSize
            .Flags = uBindInfo.dwFlags
            .Precision = uBindInfo.bPrecision
            .Scale = uBindInfo.bScale
        End With
    Next
    Exit Function
EH:
    frSetParameterInfo = ComError(FUNC_NAME)
End Function

'--- ICommandPrepare

Friend Function frPrepare(ByVal lExpectedRuns As Long) As Long
    Const FUNC_NAME     As String = "frPrepare"
    Dim lPos            As Long
    Dim hStmt           As LongPtr

    On Error GoTo EH
    If LenB(m_sText) = 0 Then
        frPrepare = DB_E_NOCOMMAND
        Exit Function
    End If
    '--- only validates the syntax, statements are compiled again on Execute
    Do While lPos < Len(m_sText)
        hStmt = SqlitePrepare(m_oSession.frDbHandle, m_sText, lPos)
        SqliteFinalize hStmt
    Loop
    m_bPrepared = True
    Exit Function
EH:
    SqliteFinalize hStmt
    frPrepare = ComError(FUNC_NAME)
End Function

Friend Function frUnprepare() As Long
    m_bPrepared = False
End Function

'--- IAccessor

Friend Function frCreateAccessor(ByVal lFlags As Long, ByVal lBindCount As LongPtr, ByVal lBindingsPtr As LongPtr, ByVal lRowSize As LongPtr, ByVal lAccessorPtr As LongPtr, ByVal lStatusPtr As LongPtr) As Long
    Dim aTypes()        As Long

    frCreateAccessor = m_oAccessors.frCreateAccessor(lFlags, lBindCount, lBindingsPtr, lRowSize, lAccessorPtr, lStatusPtr, aTypes, False, True)
End Function

'--- IColumnsInfo

Friend Function frGetColumnInfo(ByVal lCountPtr As LongPtr, ByVal lInfoPtr As LongPtr, ByVal lStringsBufferPtr As LongPtr) As Long
    frGetColumnInfo = E_NOTIMPL
End Function

Friend Function frMapColumnIDs(ByVal lCount As LongPtr, ByVal lColumnIdsPtr As LongPtr, ByVal lColumnsPtr As LongPtr) As Long
    frMapColumnIDs = E_NOTIMPL
End Function

'--- runs all statements of the text, the last one returns its rows as a rowset in oRowset
Private Function pvExecuteText(uParams As DBPARAMS, ByVal lSetIdx As Long, ByVal bWantRows As Boolean, oRowset As cOsqRowset) As Double
    Const FUNC_NAME     As String = "pvExecuteText"
    Dim hDb             As LongPtr
    Dim lPos            As Long
    Dim hStmt           As LongPtr
    Dim lStmtParams     As Long
    Dim lParamBase      As Long
    Dim bHasRow         As Boolean
    Dim hRowsetStmt     As LongPtr
    Dim lTotalChanges   As Long

    On Error GoTo EH
    hDb = m_oSession.frDbHandle
    Set oRowset = Nothing
    Do While lPos < Len(m_sText)
        '--- NULL statement handle for empty statements (stray semicolons, comments)
        hStmt = SqlitePrepare(hDb, m_sText, lPos)
        If hStmt <> 0 Then
            '--- ? placeholders are numbered across all the statements of the text
            lStmtParams = stub_sqlite3_bind_parameter_count(hStmt)
            If lStmtParams > 0 And uParams.cParamSets > 0 Then
                pvBindParams hStmt, uParams, lSetIdx, lParamBase, lStmtParams
            End If
            lParamBase = lParamBase + lStmtParams
            If stub_sqlite3_column_count(hStmt) > 0 And bWantRows And pvIsTailEmpty(lPos) Then
                bHasRow = SqliteStep(hDb, hStmt)
                hRowsetStmt = hStmt
                hStmt = 0
                Set oRowset = New cOsqRowset
                oRowset.frInitStatement m_oSession, Me, hRowsetStmt, bHasRow, m_oProps
                Exit Do
            End If
            lTotalChanges = SqliteGetTotalChanges(hDb)
            Do While SqliteStep(hDb, hStmt)
            Loop
            '--- changes() keeps the count of the last DML so DDL must not add it again
            If stub_sqlite3_stmt_readonly(hStmt) = 0 And SqliteGetTotalChanges(hDb) <> lTotalChanges Then
                pvExecuteText = pvExecuteText + SqliteGetChanges(hDb)
            End If
            SqliteFinalize hStmt
        End If
    Loop
    Exit Function
EH:
    SqliteFinalize hStmt
    PopRaiseError PushError, STR_MODULE_NAME, FUNC_NAME
End Function

Private Sub pvBindParams(ByVal hStmt As LongPtr, uParams As DBPARAMS, ByVal lSetIdx As Long, ByVal lParamBase As Long, ByVal lStmtParams As Long)
    Dim lRowPtr         As LongPtr
    Dim lIdx            As Long
    Dim uBinding        As DBBINDING
    Dim lStmtIndex      As Long
    Dim lStatus         As Long
    Dim vValue          As Variant
    Dim lResult         As Long

    lRowPtr = uParams.pData + lSetIdx * m_oAccessors.frRowSize(uParams.hAccessor)
    For lIdx = 0 To m_oAccessors.frBindingCount(uParams.hAccessor) - 1
        m_oAccessors.frGetBinding uParams.hAccessor, lIdx, uBinding
        '--- a parameter named in SetParameterInfo binds to the same name in the text, else by position
        lStmtIndex = 0
        If uBinding.iOrdinal <= m_lParamCount Then
            lStmtIndex = pvGetNamedIndex(hStmt, m_aParams(uBinding.iOrdinal - 1).Name)
        End If
        If lStmtIndex = 0 And uBinding.iOrdinal > lParamBase And uBinding.iOrdinal <= lParamBase + lStmtParams Then
            lStmtIndex = uBinding.iOrdinal - lParamBase
        End If
        If lStmtIndex > 0 And (uBinding.eParamIO And DBPARAMIO_INPUT) <> 0 Then
            lStatus = GetBindingValue(uBinding, lRowPtr, vValue)
            If lStatus <> DBSTATUS_S_OK Then
                If (uBinding.dwPart And DBPART_STATUS) <> 0 Then
                    Call PokeLong(lRowPtr + uBinding.obStatus, lStatus)
                End If
                On Error GoTo 0
                Err.Raise DB_E_ERRORSOCCURRED, , "Cannot convert the value of parameter " & uBinding.iOrdinal
            End If
            vValue = GetColumnBindValue(vValue, pvGetParamType(uBinding), m_oSession.frDataSource.frValueFlags)
            lResult = SqliteBindVariant(hStmt, lStmtIndex, vValue)
            If lResult <> SQLITE_OK Then
                On Error GoTo 0
                Err.Raise SqliteGetHResult(lResult), , SqliteGetError(m_oSession.frDbHandle, lResult)
            End If
        End If
    Next
End Sub

'--- type bound or declared (SetParameterInfo), GUID text binds as the 16-byte blob of GUID columns,
'--- DBDATE and DBTIME values as the text of SHORTDATE and TIME columns
Private Function pvGetParamType(uBinding As DBBINDING) As Long
    pvGetParamType = (uBinding.wType And &HFFFF&) And Not DBTYPE_BYREF
    Select Case pvGetParamType
    Case DBTYPE_GUID, DBTYPE_DATE, DBTYPE_DBDATE, DBTYPE_DBTIME, DBTYPE_DBTIMESTAMP
        Exit Function
    End Select
    If uBinding.iOrdinal >= 1 And uBinding.iOrdinal <= m_lParamCount Then
        pvGetParamType = GetTypeFromName(m_aParams(uBinding.iOrdinal - 1).TypeName)
    End If
End Function

'--- True when only whitespace, semicolons and comments follow position lPos
Private Function pvIsTailEmpty(ByVal lPos As Long) As Boolean
    Dim lIdx            As Long
    Dim sChar           As String

    lIdx = lPos + 1
    Do While lIdx <= Len(m_sText)
        sChar = Mid$(m_sText, lIdx, 1)
        If Mid$(m_sText, lIdx, 2) = "--" Then
            lIdx = InStr(lIdx, m_sText, vbLf)
            If lIdx = 0 Then
                Exit Do
            End If
        ElseIf Mid$(m_sText, lIdx, 2) = "/*" Then
            lIdx = InStr(lIdx + 2, m_sText, "*/")
            If lIdx = 0 Then
                Exit Do
            End If
            lIdx = lIdx + 1
        ElseIf InStr(" ;" & vbTab & vbCr & vbLf, sChar) = 0 Then
            Exit Function
        End If
        lIdx = lIdx + 1
    Loop
    pvIsTailEmpty = True
End Function

Private Function pvGetNamedIndex(ByVal hStmt As LongPtr, sName As String) As Long
    Dim baName()        As Byte
    Dim vPrefix         As Variant

    If LenB(sName) = 0 Then
        Exit Function
    End If
    '--- consumer names may omit the prefix used in the text (@name, :name, $name)
    If InStr("@:$?", Left$(sName, 1)) > 0 Then
        baName = ToUtf8Array(sName)
        pvGetNamedIndex = stub_sqlite3_bind_parameter_index(hStmt, VarPtr(baName(0)))
        Exit Function
    End If
    For Each vPrefix In Array("@", ":", "$")
        baName = ToUtf8Array(vPrefix & sName)
        pvGetNamedIndex = stub_sqlite3_bind_parameter_index(hStmt, VarPtr(baName(0)))
        If pvGetNamedIndex > 0 Then
            Exit Function
        End If
    Next
End Function

Private Function pvGetStatementParams(aNames() As String) As Long
    Const FUNC_NAME     As String = "pvGetStatementParams"
    Dim hDb             As LongPtr
    Dim lPos            As Long
    Dim hStmt           As LongPtr
    Dim lCount          As Long
    Dim lIdx            As Long

    On Error GoTo EH
    hDb = m_oSession.frDbHandle
    ReDim aNames(0 To 0) As String
    Do While lPos < Len(m_sText)
        hStmt = SqlitePrepare(hDb, m_sText, lPos)
        If hStmt <> 0 Then
            lCount = stub_sqlite3_bind_parameter_count(hStmt)
            If lCount > 0 Then
                ReDim Preserve aNames(0 To pvGetStatementParams + lCount - 1) As String
                For lIdx = 1 To lCount
                    aNames(pvGetStatementParams + lIdx - 1) = Utf8ToString(stub_sqlite3_bind_parameter_name(hStmt, lIdx))
                Next
                pvGetStatementParams = pvGetStatementParams + lCount
            End If
            SqliteFinalize hStmt
        End If
    Loop
    Exit Function
EH:
    SqliteFinalize hStmt
    PopRaiseError PushError, STR_MODULE_NAME, FUNC_NAME
End Function

'=========================================================================
' Base class events
'=========================================================================

Private Sub Class_Initialize()
    Set m_oProps = New cOsqProperties
    InitRowsetProps m_oProps
    Set m_oAccessors = New cOsqAccessors
    m_uDialect = GuidFromString(STR_DBGUID_DEFAULT)
    m_lHeaderPtr = ComCreateObject(ObjPtr(Me), Array(ucsIfcCommandText, ucsIfcCommandProperties, ucsIfcCommandWithParameters, ucsIfcCommandPrepare, _
        ucsIfcCommandAccessor, ucsIfcCommandColumnsInfo, ucsIfcCommandConvertType, ucsIfcSupportErrorInfo))
End Sub

Private Sub Class_Terminate()
    ComDestroyObject m_lHeaderPtr
End Sub
