VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cOsqSession"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'=========================================================================
'
' OledbSqlite
' OLE DB session object: opens rowsets, creates commands, local transactions
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "cOsqSession"

'=========================================================================
' Constants and member variables
'=========================================================================

Private Const XACTTRANSINFO_SIZE        As Long = 40

Private m_pHeader                   As LongPtr
Private m_oDataSource               As cOsqDataSource
Private m_oProps                    As cOsqProperties
Private m_lTxnLevel                 As Long
Private m_lTxnIsoLevel              As Long

'=========================================================================
' Error management
'=========================================================================

Private Function ComError(sFunction As String) As Long
    ComError = PopComError(PushError, STR_MODULE_NAME, sFunction)
End Function

'=========================================================================
' Properties
'=========================================================================

Friend Property Get frDataSource() As cOsqDataSource
    Set frDataSource = m_oDataSource
End Property

Friend Property Get frDbHandle() As LongPtr
    frDbHandle = m_oDataSource.frDbHandle
End Property

'=========================================================================
' Methods
'=========================================================================

Friend Sub frInit(oDataSource As cOsqDataSource)
    Set m_oDataSource = oDataSource
End Sub

Friend Function frGetUnknown() As LongPtr
    frGetUnknown = ComGetInterface(m_pHeader, ucsIfcOpenRowset)
End Function

Friend Function frQueryInterface(ByVal riid As LongPtr, ByVal lObjectPtr As LongPtr) As Long
    frQueryInterface = ComQueryInterface(m_pHeader, riid, lObjectPtr)
End Function

'--- IGetDataSource

Friend Function frGetDataSource(ByVal riid As LongPtr, ByVal lDataSourcePtr As LongPtr) As Long
    If lDataSourcePtr = 0 Then
        frGetDataSource = E_INVALIDARG
        Exit Function
    End If
    frGetDataSource = m_oDataSource.frQueryInterface(riid, lDataSourcePtr)
End Function

'--- IOpenRowset

Friend Function frOpenRowset( _
            ByVal lUnkOuter As LongPtr, _
            ByVal lTableIdPtr As LongPtr, _
            ByVal lIndexIdPtr As LongPtr, _
            ByVal riid As LongPtr, _
            ByVal lSetCount As Long, _
            ByVal lSetsPtr As LongPtr, _
            ByVal lRowsetPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frOpenRowset"
    Dim uTableId        As DBID
    Dim sTable          As String
    Dim oRowset         As cOsqRowset
    Dim hResult         As Long

    On Error GoTo EH
    If lRowsetPtr <> 0 Then
        Call ApiPokePtr(lRowsetPtr, 0)
    End If
    If lTableIdPtr = 0 And lIndexIdPtr = 0 Then
        frOpenRowset = E_INVALIDARG
        Exit Function
    End If
    If lSetCount <> 0 And lSetsPtr = 0 Then
        frOpenRowset = E_INVALIDARG
        Exit Function
    End If
    If lUnkOuter <> 0 Then
        frOpenRowset = DB_E_NOAGGREGATION
        Exit Function
    End If
    If lIndexIdPtr <> 0 Then
        frOpenRowset = DB_E_NOINDEX
        Exit Function
    End If
    Call ApiCopyMemory(VarPtr(uTableId), lTableIdPtr, LenB(uTableId))
    If uTableId.eKind <> DBKIND_NAME Or uTableId.uName = 0 Then
        frOpenRowset = DB_E_NOTABLE
        Exit Function
    End If
    sTable = StrFromPtrW(uTableId.uName)
    TraceLog "    table " & sTable
    Set oRowset = New cOsqRowset
    hResult = oRowset.frInitTable(Me, sTable, lSetCount, lSetsPtr)
    If hResult < 0 Then
        frOpenRowset = hResult
        Exit Function
    End If
    If lRowsetPtr <> 0 Then
        frOpenRowset = oRowset.frQueryInterface(riid, lRowsetPtr)
        If frOpenRowset < 0 Then
            Exit Function
        End If
    End If
    frOpenRowset = hResult
    Exit Function
EH:
    frOpenRowset = ComError(FUNC_NAME)
End Function

'--- ISessionProperties

Friend Function frGetProperties(ByVal lIdSetCount As Long, ByVal lIdSetsPtr As LongPtr, ByVal lSetCountPtr As LongPtr, ByVal lSetsPtr As LongPtr) As Long
    frGetProperties = m_oProps.frGetProperties(lIdSetCount, lIdSetsPtr, lSetCountPtr, lSetsPtr, ucsPsmSession)
End Function

Friend Function frSetProperties(ByVal lSetCount As Long, ByVal lSetsPtr As LongPtr) As Long
    frSetProperties = m_oProps.frSetProperties(lSetCount, lSetsPtr, ucsPsmSession)
End Function

'--- IDBCreateCommand

Friend Function frCreateCommand(ByVal lUnkOuter As LongPtr, ByVal riid As LongPtr, ByVal lCommandPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frCreateCommand"
    Dim oCommand        As cOsqCommand

    On Error GoTo EH
    If lCommandPtr = 0 Then
        frCreateCommand = E_INVALIDARG
        Exit Function
    End If
    Call ApiPokePtr(lCommandPtr, 0)
    If lUnkOuter <> 0 Then
        frCreateCommand = DB_E_NOAGGREGATION
        Exit Function
    End If
    Set oCommand = New cOsqCommand
    oCommand.frInit Me
    frCreateCommand = oCommand.frQueryInterface(riid, lCommandPtr)
    Exit Function
EH:
    frCreateCommand = ComError(FUNC_NAME)
End Function

'--- ITransactionLocal

Friend Function frStartTransaction(ByVal lIsoLevel As Long, ByVal lIsoFlags As Long, ByVal lOtherOptions As LongPtr, ByVal lTxnLevelPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frStartTransaction"

    On Error GoTo EH
    If lIsoFlags <> 0 Then
        frStartTransaction = XACT_E_NOISORETAIN
        Exit Function
    End If
    If m_lTxnLevel > 0 Then
        frStartTransaction = XACT_E_XTIONEXISTS
        Exit Function
    End If
    SqliteExec frDbHandle, "BEGIN"
    m_lTxnLevel = 1
    m_lTxnIsoLevel = lIsoLevel
    If lTxnLevelPtr <> 0 Then
        Call ApiPokeLong(lTxnLevelPtr, m_lTxnLevel)
    End If
    Exit Function
EH:
    frStartTransaction = ComError(FUNC_NAME)
End Function

Friend Function frCommit(ByVal fRetaining As Long, ByVal grfTC As Long, ByVal grfRM As Long) As Long
    Const FUNC_NAME     As String = "frCommit"

    On Error GoTo EH
    If m_lTxnLevel = 0 Then
        frCommit = XACT_E_NOTRANSACTION
        Exit Function
    End If
    SqliteExec frDbHandle, "COMMIT"
    m_lTxnLevel = 0
    If fRetaining <> 0 Then
        SqliteExec frDbHandle, "BEGIN"
        m_lTxnLevel = 1
    End If
    Exit Function
EH:
    frCommit = ComError(FUNC_NAME)
End Function

Friend Function frAbort(ByVal lReasonPtr As LongPtr, ByVal fRetaining As Long, ByVal fAsync As Long) As Long
    Const FUNC_NAME     As String = "frAbort"

    On Error GoTo EH
    If m_lTxnLevel = 0 Then
        frAbort = XACT_E_NOTRANSACTION
        Exit Function
    End If
    If fAsync <> 0 Then
        frAbort = XACT_E_NOTSUPPORTED
        Exit Function
    End If
    m_lTxnLevel = 0
    If Not SqliteIsAutoCommit(frDbHandle) Then
        SqliteExec frDbHandle, "ROLLBACK"
    End If
    If fRetaining <> 0 Then
        SqliteExec frDbHandle, "BEGIN"
        m_lTxnLevel = 1
    End If
    Exit Function
EH:
    frAbort = ComError(FUNC_NAME)
End Function

Friend Function frGetTransactionInfo(ByVal lInfoPtr As LongPtr) As Long
    If lInfoPtr = 0 Then
        frGetTransactionInfo = E_INVALIDARG
        Exit Function
    End If
    If m_lTxnLevel = 0 Then
        frGetTransactionInfo = XACT_E_NOTRANSACTION
        Exit Function
    End If
    Call ApiZeroMemory(lInfoPtr, XACTTRANSINFO_SIZE)
    Call ApiPokeLong(lInfoPtr + 16, m_lTxnIsoLevel)
End Function

Friend Function frGetOptionsObject(ByVal lOptionsPtr As LongPtr) As Long
    If lOptionsPtr <> 0 Then
        Call ApiPokePtr(lOptionsPtr, 0)
    End If
    frGetOptionsObject = E_NOTIMPL
End Function

'--- IDBSchemaRowset

Friend Function frGetRowset( _
            ByVal lUnkOuter As LongPtr, _
            ByVal lSchemaPtr As LongPtr, _
            ByVal lRestrictionCount As Long, _
            ByVal lRestrictionsPtr As LongPtr, _
            ByVal riid As LongPtr, _
            ByVal lSetCount As Long, _
            ByVal lSetsPtr As LongPtr, _
            ByVal lRowsetPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetRowset"
    Dim oRowset         As cOsqRowset

    On Error GoTo EH
    If lRowsetPtr = 0 Or lSchemaPtr = 0 Or (lRestrictionCount > 0 And lRestrictionsPtr = 0) Or (lSetCount > 0 And lSetsPtr = 0) Then
        frGetRowset = E_INVALIDARG
        Exit Function
    End If
    Call ApiPokePtr(lRowsetPtr, 0)
    If lUnkOuter <> 0 Then
        frGetRowset = DB_E_NOAGGREGATION
        Exit Function
    End If
    frGetRowset = OpenSchemaRowset(Me, GuidFromPtr(lSchemaPtr), lRestrictionCount, lRestrictionsPtr, oRowset)
    If frGetRowset < 0 Then
        Exit Function
    End If
    frGetRowset = oRowset.frQueryInterface(riid, lRowsetPtr)
    Exit Function
EH:
    frGetRowset = ComError(FUNC_NAME)
End Function

Friend Function frGetSchemas(ByVal lCountPtr As LongPtr, ByVal lSchemasPtr As LongPtr, ByVal lRestrictionsPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetSchemas"

    On Error GoTo EH
    frGetSchemas = GetSchemaList(lCountPtr, lSchemasPtr, lRestrictionsPtr)
    Exit Function
EH:
    frGetSchemas = ComError(FUNC_NAME)
End Function

'=========================================================================
' Base class events
'=========================================================================

Private Sub Class_Initialize()
    Set m_oProps = New cOsqProperties
    InitSessionProps m_oProps
    m_pHeader = ComCreateObject(ObjPtr(Me), Array(ucsIfcOpenRowset, ucsIfcGetDataSource, ucsIfcSessionProperties, ucsIfcDBCreateCommand, ucsIfcTransactionLocal, ucsIfcDBSchemaRowset, ucsIfcSupportErrorInfo))
End Sub

Private Sub Class_Terminate()
    If m_lTxnLevel > 0 Then
        SqliteExecQuiet frDbHandle, "ROLLBACK"
    End If
    If Not m_oDataSource Is Nothing Then
        m_oDataSource.frSessionClosed
    End If
    ComDestroyObject m_pHeader
End Sub
