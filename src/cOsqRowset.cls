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
' OLE DB rowset object
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "cOsqRowset"

'=========================================================================
' Constants and member variables
'=========================================================================

Private m_pHeader                   As LongPtr
Private m_oSession                  As cOsqSession
Private m_oProps                    As cOsqProperties
Private m_oAccessors                As cOsqAccessors
Private m_sTable                    As String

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

Friend Function frInitTable(oSession As cOsqSession, sTable As String, ByVal lSetCount As Long, ByVal lSetsPtr As LongPtr) As Long
    Set m_oSession = oSession
    m_sTable = sTable
    frInitTable = m_oProps.frSetProperties(lSetCount, lSetsPtr, ucsPsmRowset)
    m_pHeader = ComCreateObject(ObjPtr(Me), Array(ucsIfcRowsetScroll, ucsIfcRowsetAccessor, ucsIfcRowsetColumnsInfo, ucsIfcRowsetConvertType, _
        ucsIfcRowsetInfo, ucsIfcRowsetIdentity, ucsIfcSupportErrorInfo))
End Function

Friend Function frQueryInterface(ByVal riid As LongPtr, ByVal lObjectPtr As LongPtr) As Long
    frQueryInterface = ComQueryInterface(m_pHeader, riid, lObjectPtr)
End Function

'--- IRowset

Friend Function frAddRefRows(ByVal lCount As LongPtr, ByVal lRowsPtr As LongPtr, ByVal lRefCountsPtr As LongPtr, ByVal lStatusPtr As LongPtr) As Long
    frAddRefRows = E_NOTIMPL
End Function

Friend Function frGetData(ByVal hRow As LongPtr, ByVal hAccessor As LongPtr, ByVal lDataPtr As LongPtr) As Long
    frGetData = E_NOTIMPL
End Function

Friend Function frGetNextRows(ByVal hReserved As LongPtr, ByVal lOffset As LongPtr, ByVal lCount As LongPtr, ByVal lObtainedPtr As LongPtr, ByVal lRowsPtr As LongPtr) As Long
    frGetNextRows = E_NOTIMPL
End Function

Friend Function frReleaseRows(ByVal lCount As LongPtr, ByVal lRowsPtr As LongPtr, ByVal lOptionsPtr As LongPtr, ByVal lRefCountsPtr As LongPtr, ByVal lStatusPtr As LongPtr) As Long
    frReleaseRows = E_NOTIMPL
End Function

Friend Function frRestartPosition(ByVal hReserved As LongPtr) As Long
    frRestartPosition = E_NOTIMPL
End Function

'--- IRowsetLocate

Friend Function frCompare(ByVal hReserved As LongPtr, ByVal lSize1 As LongPtr, ByVal lBookmark1Ptr As LongPtr, ByVal lSize2 As LongPtr, ByVal lBookmark2Ptr As LongPtr, ByVal lComparisonPtr As LongPtr) As Long
    frCompare = E_NOTIMPL
End Function

Friend Function frGetRowsAt(ByVal hReserved1 As LongPtr, ByVal hReserved2 As LongPtr, ByVal lSize As LongPtr, ByVal lBookmarkPtr As LongPtr, ByVal lOffset As LongPtr, ByVal lCount As LongPtr, ByVal lObtainedPtr As LongPtr, ByVal lRowsPtr As LongPtr) As Long
    frGetRowsAt = E_NOTIMPL
End Function

Friend Function frGetRowsByBookmark(ByVal hReserved As LongPtr, ByVal lCount As LongPtr, ByVal lSizesPtr As LongPtr, ByVal lBookmarksPtr As LongPtr, ByVal lRowsPtr As LongPtr, ByVal lStatusPtr As LongPtr) As Long
    frGetRowsByBookmark = E_NOTIMPL
End Function

Friend Function frHash(ByVal hReserved As LongPtr, ByVal lCount As LongPtr, ByVal lSizesPtr As LongPtr, ByVal lBookmarksPtr As LongPtr, ByVal lHashesPtr As LongPtr, ByVal lStatusPtr As LongPtr) As Long
    frHash = E_NOTIMPL
End Function

'--- IRowsetScroll

Friend Function frGetApproximatePosition(ByVal hReserved As LongPtr, ByVal lSize As LongPtr, ByVal lBookmarkPtr As LongPtr, ByVal lPositionPtr As LongPtr, ByVal lRowsPtr As LongPtr) As Long
    frGetApproximatePosition = E_NOTIMPL
End Function

Friend Function frGetRowsAtRatio(ByVal hReserved1 As LongPtr, ByVal hReserved2 As LongPtr, ByVal lNumerator As LongPtr, ByVal lDenominator As LongPtr, ByVal lCount As LongPtr, ByVal lObtainedPtr As LongPtr, ByVal lRowsPtr As LongPtr) As Long
    frGetRowsAtRatio = E_NOTIMPL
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
    frGetReferencedRowset = E_NOTIMPL
End Function

Friend Function frGetSpecification(ByVal riid As LongPtr, ByVal lSpecificationPtr As LongPtr) As Long
    If lSpecificationPtr = 0 Then
        frGetSpecification = E_INVALIDARG
        Exit Function
    End If
    PokePtr lSpecificationPtr, 0
    frGetSpecification = m_oSession.frQueryInterface(riid, lSpecificationPtr)
End Function

'--- IRowsetIdentity

Friend Function frIsSameRow(ByVal hThisRow As LongPtr, ByVal hThatRow As LongPtr) As Long
    frIsSameRow = E_NOTIMPL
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

'=========================================================================
' Base class events
'=========================================================================

Private Sub Class_Initialize()
    Set m_oProps = New cOsqProperties
    InitRowsetProps m_oProps
    Set m_oAccessors = New cOsqAccessors
End Sub

Private Sub Class_Terminate()
    ComDestroyObject m_pHeader
End Sub
