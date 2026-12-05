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
' OLE DB command object: executes SQL text
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "cOsqCommand"

'=========================================================================
' Constants and member variables
'=========================================================================

Private m_pHeader                   As LongPtr
Private m_oSession                  As cOsqSession
Private m_oProps                    As cOsqProperties
Private m_oAccessors                As cOsqAccessors
Private m_sText                     As String
Private m_uDialect                  As VBGUID
Private m_bPrepared                 As Boolean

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

Friend Function frQueryInterface(ByVal riid As LongPtr, ByVal lObjectPtr As LongPtr) As Long
    frQueryInterface = ComQueryInterface(m_pHeader, riid, lObjectPtr)
End Function

'--- ICommand

Friend Function frCancel() As Long
    frCancel = S_OK
End Function

Friend Function frExecute(ByVal lUnkOuter As LongPtr, ByVal riid As LongPtr, ByVal lParamsPtr As LongPtr, ByVal lRowsAffectedPtr As LongPtr, ByVal lRowsetPtr As LongPtr) As Long
    frExecute = E_NOTIMPL
End Function

Friend Function frGetDBSession(ByVal riid As LongPtr, ByVal lSessionPtr As LongPtr) As Long
    If lSessionPtr = 0 Then
        frGetDBSession = E_INVALIDARG
        Exit Function
    End If
    frGetDBSession = m_oSession.frQueryInterface(riid, lSessionPtr)
End Function

'--- ICommandText

Friend Function frGetCommandText(ByVal lDialectPtr As LongPtr, ByVal lTextPtr As LongPtr) As Long
    Const FUNC_NAME     As String = "frGetCommandText"

    On Error GoTo EH
    If lTextPtr = 0 Then
        frGetCommandText = E_INVALIDARG
        Exit Function
    End If
    PokePtr lTextPtr, 0
    If LenB(m_sText) = 0 Then
        frGetCommandText = DB_E_NOCOMMAND
        Exit Function
    End If
    If lDialectPtr <> 0 Then
        CopyMem lDialectPtr, VarPtr(m_uDialect), 16
    End If
    PokePtr lTextPtr, AllocWStr(m_sText)
    Exit Function
EH:
    frGetCommandText = ComError(FUNC_NAME)
End Function

Friend Function frSetCommandText(ByVal lDialectPtr As LongPtr, ByVal lTextPtr As LongPtr) As Long
    m_sText = StrFromPtrW(lTextPtr)
    If lDialectPtr <> 0 Then
        m_uDialect = GuidFromPtr(lDialectPtr)
    Else
        m_uDialect = GuidFromString(STR_DBGUID_DEFAULT)
    End If
    m_bPrepared = False
End Function

'--- ICommandProperties

Friend Function frGetProperties(ByVal lIdSetCount As Long, ByVal lIdSetsPtr As LongPtr, ByVal lSetCountPtr As LongPtr, ByVal lSetsPtr As LongPtr) As Long
    frGetProperties = m_oProps.frGetProperties(lIdSetCount, lIdSetsPtr, lSetCountPtr, lSetsPtr, ucsPsmRowset)
End Function

Friend Function frSetProperties(ByVal lSetCount As Long, ByVal lSetsPtr As LongPtr) As Long
    frSetProperties = m_oProps.frSetProperties(lSetCount, lSetsPtr, ucsPsmRowset)
End Function

'--- ICommandWithParameters

Friend Function frGetParameterInfo(ByVal lCountPtr As LongPtr, ByVal lInfoPtr As LongPtr, ByVal lNamesBufferPtr As LongPtr) As Long
    frGetParameterInfo = E_NOTIMPL
End Function

Friend Function frMapParameterNames(ByVal lCount As LongPtr, ByVal lNamesPtr As LongPtr, ByVal lOrdinalsPtr As LongPtr) As Long
    frMapParameterNames = E_NOTIMPL
End Function

Friend Function frSetParameterInfo(ByVal lCount As LongPtr, ByVal lOrdinalsPtr As LongPtr, ByVal lBindInfoPtr As LongPtr) As Long
    frSetParameterInfo = E_NOTIMPL
End Function

'--- ICommandPrepare

Friend Function frPrepare(ByVal lExpectedRuns As Long) As Long
    frPrepare = E_NOTIMPL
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

'=========================================================================
' Base class events
'=========================================================================

Private Sub Class_Initialize()
    Set m_oProps = New cOsqProperties
    InitRowsetProps m_oProps
    Set m_oAccessors = New cOsqAccessors
    m_uDialect = GuidFromString(STR_DBGUID_DEFAULT)
    m_pHeader = ComCreateObject(ObjPtr(Me), Array(ucsIfcCommandText, ucsIfcCommandProperties, ucsIfcCommandWithParameters, ucsIfcCommandPrepare, _
        ucsIfcCommandAccessor, ucsIfcCommandColumnsInfo, ucsIfcCommandConvertType, ucsIfcSupportErrorInfo))
End Sub

Private Sub Class_Terminate()
    ComDestroyObject m_pHeader
End Sub
