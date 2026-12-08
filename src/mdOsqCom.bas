Attribute VB_Name = "mdOsqCom"
'=========================================================================
'
' OledbSqlite
' Lightweight COM objects for the OLE DB provider
'
' A provider object is a VB class (the owner) plus one block of memory (the
' header) that COM sees. The header holds the COM reference count, the
' owner pointer and one tear-off slot per supported interface. A slot is
' [vtable][header][interface kind] so every thunk finds the header at
' This + PTR_SIZE. While the COM count is above zero the header holds a
' reference on the owner and the owner frees the header in its
' Class_Terminate. The first slot is the identity (IUnknown) of the object.
'
' Thunks only forward to Friend methods of the owner. They live in one
' standard module per owner class, which registers its vtables here.
'
' The VB runtime keeps the project of an ActiveX DLL only while instances
' of its public classes live: once the client released its last Provider
' it resets the project on DllCanUnloadNow and terminates the provider
' objects ADO still holds. So while any header lives the module holds a
' Provider of its own (m_oKeepAlive), per thread as all module data. Only
' the DLL project defines OSQ_DLL, the EXE projects have no Provider.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "mdOsqCom"

'=========================================================================
' Public enums
'=========================================================================

Public Enum UcsOsqInterface
    ucsIfcSupportErrorInfo = 1
    ucsIfcDBInitialize
    ucsIfcDBProperties
    ucsIfcDBInfo
    ucsIfcDBCreateSession
    ucsIfcPersist
    ucsIfcGetDataSource
    ucsIfcOpenRowset
    ucsIfcSessionProperties
    ucsIfcDBCreateCommand
    ucsIfcTransactionLocal
    ucsIfcDBSchemaRowset
    ucsIfcCommandText
    ucsIfcCommandProperties
    ucsIfcCommandWithParameters
    ucsIfcCommandPrepare
    ucsIfcCommandAccessor
    ucsIfcCommandColumnsInfo
    ucsIfcCommandConvertType
    ucsIfcRowset
    ucsIfcRowsetScroll
    ucsIfcRowsetAccessor
    ucsIfcRowsetColumnsInfo
    ucsIfcRowsetColumnsRowset
    ucsIfcRowsetConvertType
    ucsIfcRowsetInfo
    ucsIfcRowsetIdentity
    ucsIfcRowsetChange
    ucsIfcRowsetUpdate
    ucsIfcRowsetResynch
    ucsIfcRowsetIndex
    ucsIfcRowsetFind
    ucsIfcRowsetView
    ucsIfcChapteredRowset
    ucsIfcViewChapter
    ucsIfcViewFilter
    ucsIfcViewSort
    ucsIfcViewAccessor
    ucsIfcViewColumnsInfo
    ucsIfcConnectionPointContainer
    ucsIfcConnectionPoint
    ucsIfcSequentialStream
    ucsIfcClassFactory
    [_ucsIfcMax]
End Enum

'=========================================================================
' API
'=========================================================================


'=========================================================================
' Constants and member variables
'=========================================================================

Private Const HDR_REFS                  As Long = 0
Private Const HDR_OWNER                 As Long = PTR_SIZE
Private Const HDR_COUNT                 As Long = 2 * PTR_SIZE
Private Const HDR_SLOTS                 As Long = 3 * PTR_SIZE
Private Const SLOT_HEADER               As Long = PTR_SIZE
Private Const SLOT_KIND                 As Long = 2 * PTR_SIZE
Private Const SLOT_SIZE                 As Long = 3 * PTR_SIZE
Private Const MAX_IIDS                  As Long = 4
Private Const VTBL_CAPACITY             As Long = 1024

Private m_bInit                     As Boolean
Private m_aVtbl(0 To VTBL_CAPACITY - 1) As LongPtr
Private m_lVtblUsed                 As Long
Private m_aVtblStart(0 To [_ucsIfcMax]) As Long
Private m_aIid(0 To [_ucsIfcMax], 0 To MAX_IIDS - 1, 0 To 3) As Long
Private m_aIidCount(0 To [_ucsIfcMax]) As Long
Private m_aIfcName(0 To [_ucsIfcMax]) As String
Private m_aIidUnknown(0 To 3)       As Long
Private m_lObjects                  As Long
#If OSQ_DLL Then
    Private m_oKeepAlive            As Provider
#End If
Private m_cKnownIids                As Collection

'=========================================================================
' Functions
'=========================================================================

Public Sub ComInit()
    If m_bInit Then
        Exit Sub
    End If
    m_bInit = True
    pvParseIid STR_IID_IUnknown, m_aIidUnknown
    ComRegisterInterface ucsIfcSupportErrorInfo, STR_IID_ISupportErrorInfo, "ISupportErrorInfo", _
        pvAddr(AddressOf pvInterfaceSupportsErrorInfo)
    RegisterDataSourceVtables
    RegisterSessionVtables
    RegisterCommandVtables
    RegisterRowsetVtables
    RegisterViewVtables
    RegisterStreamVtables
    RegisterClassFactoryVtables
End Sub

Public Sub ComRegisterInterface(ByVal eKind As UcsOsqInterface, sIids As String, sName As String, ParamArray Methods() As Variant)
    Dim vSplit          As Variant
    Dim lIdx            As Long
    Dim aGuid(0 To 3)   As Long

    vSplit = Split(sIids, "|")
    m_aIidCount(eKind) = UBound(vSplit) + 1
    For lIdx = 0 To UBound(vSplit)
        pvParseIid CStr(vSplit(lIdx)), aGuid
        m_aIid(eKind, lIdx, 0) = aGuid(0)
        m_aIid(eKind, lIdx, 1) = aGuid(1)
        m_aIid(eKind, lIdx, 2) = aGuid(2)
        m_aIid(eKind, lIdx, 3) = aGuid(3)
    Next
    m_aIfcName(eKind) = sName
    m_aVtblStart(eKind) = m_lVtblUsed
    m_aVtbl(m_lVtblUsed) = pvAddr(AddressOf pvQueryInterface)
    m_aVtbl(m_lVtblUsed + 1) = pvAddr(AddressOf pvAddRef)
    m_aVtbl(m_lVtblUsed + 2) = pvAddr(AddressOf pvRelease)
    m_lVtblUsed = m_lVtblUsed + 3
    For lIdx = 0 To UBound(Methods)
        m_aVtbl(m_lVtblUsed) = Methods(lIdx)
        m_lVtblUsed = m_lVtblUsed + 1
    Next
End Sub

Public Sub ComRegisterAlias(ByVal eKind As UcsOsqInterface, ByVal eSource As UcsOsqInterface, sIids As String, sName As String)
    Dim vSplit          As Variant
    Dim lIdx            As Long
    Dim aGuid(0 To 3)   As Long

    vSplit = Split(sIids, "|")
    m_aIidCount(eKind) = UBound(vSplit) + 1
    For lIdx = 0 To UBound(vSplit)
        pvParseIid CStr(vSplit(lIdx)), aGuid
        m_aIid(eKind, lIdx, 0) = aGuid(0)
        m_aIid(eKind, lIdx, 1) = aGuid(1)
        m_aIid(eKind, lIdx, 2) = aGuid(2)
        m_aIid(eKind, lIdx, 3) = aGuid(3)
    Next
    m_aIfcName(eKind) = sName
    m_aVtblStart(eKind) = m_aVtblStart(eSource)
End Sub

Public Function ComCreateObject(ByVal lOwnerPtr As LongPtr, Kinds As Variant) As LongPtr
    Dim lIdx            As Long
    Dim lSlotPtr        As LongPtr
    Dim eKind           As UcsOsqInterface

    ComInit
    ComCreateObject = AllocMem(HDR_SLOTS + (UBound(Kinds) + 1) * SLOT_SIZE)
    m_lObjects = m_lObjects + 1
#If OSQ_DLL Then
    If m_oKeepAlive Is Nothing Then
        Set m_oKeepAlive = New Provider
    End If
#End If
    Call PokePtr(ComCreateObject + HDR_OWNER, lOwnerPtr)
    Call PokeLong(ComCreateObject + HDR_COUNT, UBound(Kinds) + 1)
    For lIdx = 0 To UBound(Kinds)
        eKind = Kinds(lIdx)
        lSlotPtr = ComCreateObject + HDR_SLOTS + lIdx * SLOT_SIZE
        Call PokePtr(lSlotPtr, VarPtr(m_aVtbl(m_aVtblStart(eKind))))
        Call PokePtr(lSlotPtr + SLOT_HEADER, ComCreateObject)
        Call PokeLong(lSlotPtr + SLOT_KIND, eKind)
    Next
    If TraceEnabled() Then
        TraceLog "  +obj " & m_aIfcName(Kinds(0)) & " &H" & Hex$(ComCreateObject)
    End If
End Function

'--- called from Class_Terminate of the owners so no error handler, the last header lets the project go
Public Sub ComDestroyObject(ByVal lHeaderPtr As LongPtr)
    If lHeaderPtr = NULL_PTR Then
        Exit Sub
    End If
    FreeMem lHeaderPtr
    m_lObjects = m_lObjects - 1
#If OSQ_DLL Then
    If m_lObjects = 0 Then
        Set m_oKeepAlive = Nothing
    End If
#End If
End Sub

Public Function ComGetOwner(ByVal This As LongPtr) As LongPtr
    ComGetOwner = PeekPtr(PeekPtr(This + SLOT_HEADER) + HDR_OWNER)
End Function

Public Function ComGetInterface(ByVal lHeaderPtr As LongPtr, ByVal eKind As UcsOsqInterface) As LongPtr
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim lSlotPtr        As LongPtr

    lCount = PeekLong(lHeaderPtr + HDR_COUNT)
    For lIdx = 0 To lCount - 1
        lSlotPtr = lHeaderPtr + HDR_SLOTS + lIdx * SLOT_SIZE
        If PeekLong(lSlotPtr + SLOT_KIND) = eKind Then
            pvHeaderAddRef lHeaderPtr
            ComGetInterface = lSlotPtr
            Exit Function
        End If
    Next
End Function

Public Function ComQueryInterface(ByVal lHeaderPtr As LongPtr, ByVal lIidPtr As LongPtr, ByVal lObjectPtr As LongPtr) As Long
    Dim lSlotPtr        As LongPtr

    If lObjectPtr = 0 Then
        ComQueryInterface = E_POINTER
        Exit Function
    End If
    lSlotPtr = pvFindSlot(lHeaderPtr, lIidPtr)
    Call PokePtr(lObjectPtr, lSlotPtr)
    If lSlotPtr = 0 Then
        ComQueryInterface = E_NOINTERFACE
    Else
        pvHeaderAddRef lHeaderPtr
    End If
    If TraceEnabled() Then
        TraceLog "  QI " & m_aIfcName(PeekLong(lHeaderPtr + HDR_SLOTS + SLOT_KIND)) & " for " & GetIidName(lIidPtr) & IIf(lSlotPtr = 0, " -> E_NOINTERFACE", " -> ok")
    End If
End Function

Public Sub ComAddRef(ByVal lHeaderPtr As LongPtr)
    pvHeaderAddRef lHeaderPtr
End Sub

Public Function ComRelease(ByVal lHeaderPtr As LongPtr) As Long
    ComRelease = pvHeaderRelease(lHeaderPtr)
End Function

Public Function ComGetRefCount(ByVal lHeaderPtr As LongPtr) As Long
    ComGetRefCount = PeekLong(lHeaderPtr + HDR_REFS)
End Function

Public Function ComThunkError(sModule As String, sFunction As String) As Long
    ComThunkError = PopComError(PushError, sModule, sFunction)
End Function

Public Sub ComTrace(sMethod As String, ByVal hResult As Long)
    TraceLog sMethod & " -> " & GetHResultName(hResult)
End Sub

Public Function ComTraceIdSets(ByVal lCount As Long, ByVal lIdSetsPtr As LongPtr) As String
    Dim uIdSet          As DBPROPIDSET
    Dim lIdx            As Long
    Dim sText           As String
    Dim lJdx            As Long

    If Not TraceEnabled() Or lIdSetsPtr = NULL_PTR Then
        Exit Function
    End If
    For lIdx = 0 To lCount - 1
        Call CopyMemory(uIdSet, ByVal lIdSetsPtr + lIdx * LenB(uIdSet), LenB(uIdSet))
        sText = sText & IIf(lIdx > 0, ", ", vbNullString) & GetPropSetName(uIdSet.guidPropertySet) & "["
        For lJdx = 0 To uIdSet.cPropertyIDs - 1
            sText = sText & IIf(lJdx > 0, ",", vbNullString) & "&H" & Hex$(PeekLong(uIdSet.rgPropertyIDs + lJdx * 4))
        Next
        sText = sText & "]"
    Next
    ComTraceIdSets = "(" & sText & ")"
End Function

Public Function ComTraceBookmark(ByVal lSize As LongPtr, ByVal lPtr As LongPtr) As String
    If lPtr = NULL_PTR Then
        ComTraceBookmark = "bmk NULL"
    ElseIf lSize = 1 Then
        ComTraceBookmark = "bmk " & Choose((PeekInt(lPtr) And &HFF) + 1, "INVALID", "FIRST", "LAST", "?")
    ElseIf lSize = 4 Then
        ComTraceBookmark = "bmk " & PeekLong(lPtr)
    Else
        ComTraceBookmark = "bmk cb=" & lSize
    End If
End Function

Public Function ComTraceBindings(ByVal lCount As LongPtr, ByVal lBindingsPtr As LongPtr) As String
    Dim uBinding        As DBBINDING
    Dim lIdx            As Long
    Dim sText           As String

    If Not TraceEnabled() Or lBindingsPtr = NULL_PTR Then
        Exit Function
    End If
    For lIdx = 0 To lCount - 1
        Call CopyMemory(uBinding, ByVal lBindingsPtr + lIdx * LenB(uBinding), LenB(uBinding))
        sText = sText & IIf(lIdx > 0, " ", vbNullString) & uBinding.iOrdinal & ":" & (uBinding.wType And &HFFFF&) & ":" & uBinding.dwPart & ":" & uBinding.cbMaxLen & "@" & uBinding.obValue & "/" & uBinding.obLength & "/" & uBinding.obStatus & IIf(uBinding.dwMemOwner <> 0, ":prov", vbNullString)
    Next
    ComTraceBindings = ", " & lCount & " [" & sText & "]"
End Function

Public Function GetHResultName(ByVal hResult As Long) As String
    Select Case hResult
    Case S_OK
        GetHResultName = "S_OK"
    Case S_FALSE
        GetHResultName = "S_FALSE"
    Case E_NOINTERFACE
        GetHResultName = "E_NOINTERFACE"
    Case E_NOTIMPL
        GetHResultName = "E_NOTIMPL"
    Case E_INVALIDARG
        GetHResultName = "E_INVALIDARG"
    Case E_FAIL
        GetHResultName = "E_FAIL"
    Case E_UNEXPECTED
        GetHResultName = "E_UNEXPECTED"
    Case DB_S_ERRORSOCCURRED
        GetHResultName = "DB_S_ERRORSOCCURRED"
    Case DB_E_ERRORSOCCURRED
        GetHResultName = "DB_E_ERRORSOCCURRED"
    Case DB_S_ENDOFROWSET
        GetHResultName = "DB_S_ENDOFROWSET"
    Case Else
        GetHResultName = "&H" & Hex$(hResult)
    End Select
End Function

Public Function GetIidName(ByVal lIidPtr As LongPtr) As String
    Dim sGuid           As String

    sGuid = GuidToString(GuidFromPtr(lIidPtr))
    If m_cKnownIids Is Nothing Then
        pvInitKnownIids
    End If
    On Error GoTo QH
    GetIidName = m_cKnownIids.Item(sGuid)
    Exit Function
QH:
    GetIidName = sGuid
End Function

Public Function GetGuidName(uGuid As VBGUID) As String
    GetGuidName = GetIidName(VarPtr(uGuid))
End Function

'--- calling COM interfaces through raw pointers

Public Sub UnkAddRef(ByVal lUnkPtr As LongPtr)
    Dim pTemp           As IUnknownUnrestricted

    If lUnkPtr = 0 Then
        Exit Sub
    End If
    Call PokePtr(VarPtr(pTemp), lUnkPtr)
    Call pTemp.AddRef
    Call PokePtr(VarPtr(pTemp), NULL_PTR)
End Sub

Public Sub UnkRelease(ByVal lUnkPtr As LongPtr)
    Dim pTemp           As IUnknownUnrestricted

    If lUnkPtr = 0 Then
        Exit Sub
    End If
    Call PokePtr(VarPtr(pTemp), lUnkPtr)
    Call pTemp.Release
    Call PokePtr(VarPtr(pTemp), NULL_PTR)
End Sub

Public Function UnkQueryInterface(ByVal lUnkPtr As LongPtr, ByVal lIidPtr As LongPtr, ByVal lObjectPtr As LongPtr) As Long
    Dim pTemp           As IUnknownUnrestricted

    Call PokePtr(VarPtr(pTemp), lUnkPtr)
    UnkQueryInterface = pTemp.QueryInterface(lIidPtr, lObjectPtr)
    Call PokePtr(VarPtr(pTemp), NULL_PTR)
End Function

Private Function pvFindSlot(ByVal lHeaderPtr As LongPtr, ByVal lIidPtr As LongPtr) As LongPtr
    Dim aGuid(0 To 3)   As Long
    Dim lCount          As Long
    Dim lIdx            As Long
    Dim lJdx            As Long
    Dim lSlotPtr        As LongPtr
    Dim eKind           As UcsOsqInterface

    Call CopyMemory(aGuid(0), ByVal lIidPtr, 16)
    If aGuid(0) = m_aIidUnknown(0) And aGuid(1) = m_aIidUnknown(1) And aGuid(2) = m_aIidUnknown(2) And aGuid(3) = m_aIidUnknown(3) Then
        pvFindSlot = lHeaderPtr + HDR_SLOTS
        Exit Function
    End If
    lCount = PeekLong(lHeaderPtr + HDR_COUNT)
    For lIdx = 0 To lCount - 1
        lSlotPtr = lHeaderPtr + HDR_SLOTS + lIdx * SLOT_SIZE
        eKind = PeekLong(lSlotPtr + SLOT_KIND)
        For lJdx = 0 To m_aIidCount(eKind) - 1
            If m_aIid(eKind, lJdx, 0) = aGuid(0) Then
                If m_aIid(eKind, lJdx, 1) = aGuid(1) And m_aIid(eKind, lJdx, 2) = aGuid(2) And m_aIid(eKind, lJdx, 3) = aGuid(3) Then
                    pvFindSlot = lSlotPtr
                    Exit Function
                End If
            End If
        Next
    Next
End Function

Private Sub pvHeaderAddRef(ByVal lHeaderPtr As LongPtr)
    Dim lRefs           As Long

    lRefs = PeekLong(lHeaderPtr + HDR_REFS) + 1
    Call PokeLong(lHeaderPtr + HDR_REFS, lRefs)
    If lRefs = 1 Then
        UnkAddRef PeekPtr(lHeaderPtr + HDR_OWNER)
    End If
End Sub

Private Function pvHeaderRelease(ByVal lHeaderPtr As LongPtr) As Long
    Dim lRefs           As Long

    lRefs = PeekLong(lHeaderPtr + HDR_REFS) - 1
    Call PokeLong(lHeaderPtr + HDR_REFS, lRefs)
    If lRefs = 0 Then
        If TraceEnabled() Then
            TraceLog "  -obj " & m_aIfcName(PeekLong(lHeaderPtr + HDR_SLOTS + SLOT_KIND)) & " &H" & Hex$(lHeaderPtr)
        End If
        '--- may run the owner's Class_Terminate, which frees pHeader
        UnkRelease PeekPtr(lHeaderPtr + HDR_OWNER)
    End If
    pvHeaderRelease = lRefs
End Function

Private Sub pvParseIid(sGuid As String, aGuid() As Long)
    Dim uGuid           As VBGUID

    uGuid = GuidFromString(sGuid)
    Call CopyMemory(aGuid(0), uGuid, 16)
End Sub

Private Function pvAddr(ByVal lFuncPtr As LongPtr) As LongPtr
    pvAddr = lFuncPtr
End Function

Private Sub pvInitKnownIids()
    Set m_cKnownIids = New Collection
    pvAddKnownIids Array( _
            STR_IID_IUnknown, "IUnknown", STR_IID_ISupportErrorInfo, "ISupportErrorInfo", STR_IID_IErrorInfo, "IErrorInfo", _
            STR_IID_ICreateErrorInfo, "ICreateErrorInfo", STR_IID_IErrorRecords, "IErrorRecords", STR_IID_IErrorLookup, "IErrorLookup", _
            STR_IID_ISQLErrorInfo, "ISQLErrorInfo", STR_IID_IPersist, "IPersist", STR_IID_ISequentialStream, "ISequentialStream", _
            STR_IID_IConnectionPointContainer, "IConnectionPointContainer", STR_IID_IConnectionPoint, "IConnectionPoint")
    pvAddKnownIids Array( _
            STR_IID_IEnumConnectionPoints, "IEnumConnectionPoints", STR_IID_IEnumConnections, "IEnumConnections", _
            STR_IID_IDataConvert, "IDataConvert", STR_IID_IDCInfo, "IDCInfo", STR_IID_IDBInitialize, "IDBInitialize", _
            STR_IID_IDBProperties, "IDBProperties", STR_IID_IDBInfo, "IDBInfo", STR_IID_IDBCreateSession, "IDBCreateSession", _
            STR_IID_IGetDataSource, "IGetDataSource", STR_IID_IOpenRowset, "IOpenRowset", STR_IID_ISessionProperties, "ISessionProperties", _
            STR_IID_IDBCreateCommand, "IDBCreateCommand", STR_IID_IDBSchemaRowset, "IDBSchemaRowset", STR_IID_ITransaction, "ITransaction", _
            STR_IID_ITransactionOptions, "ITransactionOptions", STR_IID_ITransactionLocal, "ITransactionLocal", STR_IID_ICommand, "ICommand", _
            STR_IID_ICommandText, "ICommandText", STR_IID_ICommandProperties, "ICommandProperties", _
            STR_IID_ICommandWithParameters, "ICommandWithParameters", STR_IID_ICommandPrepare, "ICommandPrepare", _
            STR_IID_IMultipleResults, "IMultipleResults", STR_IID_IAccessor, "IAccessor", STR_IID_IColumnsInfo, "IColumnsInfo", _
            STR_IID_IColumnsRowset, "IColumnsRowset", STR_IID_IConvertType, "IConvertType", STR_IID_IRowset, "IRowset", _
            STR_IID_IRowsetInfo, "IRowsetInfo", STR_IID_IRowsetLocate, "IRowsetLocate", STR_IID_IRowsetScroll, "IRowsetScroll", _
            STR_IID_IRowsetIdentity, "IRowsetIdentity")
    pvAddKnownIids Array( _
            STR_IID_IRowsetBookmark, "IRowsetBookmark", STR_IID_IChapteredRowset, "IChapteredRowset", _
            STR_IID_IRowsetNotify, "IRowsetNotify", STR_IID_IRowsetChange, "IRowsetChange", STR_IID_IRowsetUpdate, "IRowsetUpdate", _
            STR_IID_IRowsetResynch, "IRowsetResynch", STR_IID_IRowsetRefresh, "IRowsetRefresh", STR_IID_IRowsetFind, "IRowsetFind", _
            STR_IID_IRowsetIndex, "IRowsetIndex", STR_IID_IRowPosition, "IRowPosition", STR_IID_IRowPositionChange, "IRowPositionChange", _
            STR_IID_IRowsetView, "IRowsetView", STR_IID_IViewChapter, "IViewChapter", STR_IID_IViewFilter, "IViewFilter", _
            STR_IID_IViewRowset, "IViewRowset", STR_IID_IViewSort, "IViewSort", _
            STR_IID_IMarshal, "IMarshal", STR_IID_IStdMarshalInfo, "IStdMarshalInfo", STR_IID_IIdentityUnmarshal, "IIdentityUnmarshal", _
            STR_IID_IDispatch, "IDispatch", STR_IID_IProvideClassInfo, "IProvideClassInfo", STR_IID_IAgileObject, "IAgileObject", _
            STR_IID_IExternalConnection, "IExternalConnection", STR_IID_IRowsetCurrentIndex, "IRowsetCurrentIndex", _
            STR_IID_IRowsetExactScroll, "IRowsetExactScroll")
End Sub

Private Sub pvAddKnownIids(vList As Variant)
    Dim vElem           As Variant
    Dim vSplit          As Variant

    For Each vElem In vList
        If IsEmpty(vSplit) Then
            vSplit = vElem
        Else
            m_cKnownIids.Add CStr(vElem), GuidToString(GuidFromString(CStr(vSplit)))
            vSplit = Empty
        End If
    Next
End Sub

'=========================================================================
' Interface IUnknown (shared by every vtable)
'=========================================================================

Private Function pvQueryInterface(ByVal This As LongPtr, ByVal riid As LongPtr, ByVal ppvObject As LongPtr) As Long
    On Error GoTo EH
    pvQueryInterface = ComQueryInterface(PeekPtr(This + SLOT_HEADER), riid, ppvObject)
    Exit Function
EH:
    pvQueryInterface = ComThunkError(STR_MODULE_NAME, "pvQueryInterface")
End Function

Private Function pvAddRef(ByVal This As LongPtr) As Long
    Dim pHeader         As LongPtr

    On Error GoTo EH
    pHeader = PeekPtr(This + SLOT_HEADER)
    pvHeaderAddRef pHeader
    pvAddRef = PeekLong(pHeader + HDR_REFS)
    If TraceEnabled() Then
        TraceLog "    AddRef " & m_aIfcName(PeekLong(This + SLOT_KIND)) & " -> " & pvAddRef
    End If
    Exit Function
EH:
    pvAddRef = ComThunkError(STR_MODULE_NAME, "pvAddRef")
End Function

Private Function pvRelease(ByVal This As LongPtr) As Long
    On Error GoTo EH
    If TraceEnabled() Then
        TraceLog "    Release " & m_aIfcName(PeekLong(This + SLOT_KIND)) & " -> " & (PeekLong(PeekPtr(This + SLOT_HEADER) + HDR_REFS) - 1)
    End If
    pvRelease = pvHeaderRelease(PeekPtr(This + SLOT_HEADER))
    Exit Function
EH:
    pvRelease = ComThunkError(STR_MODULE_NAME, "pvRelease")
End Function

'=========================================================================
' Interface ISupportErrorInfo
'=========================================================================

Private Function pvInterfaceSupportsErrorInfo(ByVal This As LongPtr, ByVal riid As LongPtr) As Long
    On Error GoTo EH
    pvInterfaceSupportsErrorInfo = S_OK
    Exit Function
EH:
    pvInterfaceSupportsErrorInfo = ComThunkError(STR_MODULE_NAME, "pvInterfaceSupportsErrorInfo")
End Function
