Attribute VB_Name = "mdOsqDataSource"
'=========================================================================
'
' OledbSqlite
' Vtable thunks of the data source object (cOsqDataSource)
'
' IDBInitialize, IDBProperties, IDBInfo, IDBCreateSession and IPersist.
'
' Every thunk is ComTrace(<interface.method>, <owner>.frXxx(...)) with an
' error handler that turns a VB error into an HRESULT and IErrorInfo
' (ComThunkError), so no error reaches the consumer's C code and no dialog
' shows. The owner is found from This through the header of the object.
'
'=========================================================================
Option Explicit
DefObj A-Z
Private Const STR_MODULE_NAME As String = "mdOsqDataSource"

'=========================================================================
' Functions
'=========================================================================

Public Sub RegisterDataSourceVtables()
    ComRegisterInterface ucsIfcDBInitialize, STR_IID_IDBInitialize, "IDBInitialize", _
        pvAddr(AddressOf pvInitialize), _
        pvAddr(AddressOf pvUninitialize)
    ComRegisterInterface ucsIfcDBProperties, STR_IID_IDBProperties, "IDBProperties", _
        pvAddr(AddressOf pvGetProperties), _
        pvAddr(AddressOf pvGetPropertyInfo), _
        pvAddr(AddressOf pvSetProperties)
    ComRegisterInterface ucsIfcDBInfo, STR_IID_IDBInfo, "IDBInfo", _
        pvAddr(AddressOf pvGetKeywords), _
        pvAddr(AddressOf pvGetLiteralInfo)
    ComRegisterInterface ucsIfcDBCreateSession, STR_IID_IDBCreateSession, "IDBCreateSession", _
        pvAddr(AddressOf pvCreateSession)
    ComRegisterInterface ucsIfcPersist, STR_IID_IPersist, "IPersist", _
        pvAddr(AddressOf pvGetClassID)
End Sub

Private Function pvAddr(ByVal lFuncPtr As LongPtr) As LongPtr
    pvAddr = lFuncPtr
End Function

Private Function pvGetOwner(ByVal This As LongPtr) As cOsqDataSource
    Call ApiVbaObjSetAddref(VarPtr(pvGetOwner), ComGetOwner(This))
End Function

'=========================================================================
' Interface IDBInitialize
'=========================================================================

Private Function pvInitialize(ByVal This As LongPtr) As Long
    On Error GoTo EH
    pvInitialize = ComTrace("IDBInitialize.Initialize", pvGetOwner(This).frInitialize())
    Exit Function
EH:
    pvInitialize = ComThunkError(STR_MODULE_NAME, "pvInitialize")
End Function

Private Function pvUninitialize(ByVal This As LongPtr) As Long
    On Error GoTo EH
    pvUninitialize = ComTrace("IDBInitialize.Uninitialize", pvGetOwner(This).frUninitialize())
    Exit Function
EH:
    pvUninitialize = ComThunkError(STR_MODULE_NAME, "pvUninitialize")
End Function

'=========================================================================
' Interface IDBProperties
'=========================================================================

Private Function pvGetProperties(ByVal This As LongPtr, ByVal cPropertyIDSets As Long, ByVal rgPropertyIDSets As LongPtr, ByVal pcPropertySets As LongPtr, ByVal prgPropertySets As LongPtr) As Long
    On Error GoTo EH
    pvGetProperties = ComTrace("IDBProperties.GetProperties" & ComTraceIdSets(cPropertyIDSets, rgPropertyIDSets), _
        pvGetOwner(This).frGetProperties(cPropertyIDSets, rgPropertyIDSets, pcPropertySets, prgPropertySets))
    Exit Function
EH:
    pvGetProperties = ComThunkError(STR_MODULE_NAME, "pvGetProperties")
End Function

Private Function pvGetPropertyInfo(ByVal This As LongPtr, ByVal cPropertyIDSets As Long, ByVal rgPropertyIDSets As LongPtr, ByVal pcPropertyInfoSets As LongPtr, ByVal prgPropertyInfoSets As LongPtr, ByVal ppDescBuffer As LongPtr) As Long
    On Error GoTo EH
    pvGetPropertyInfo = ComTrace("IDBProperties.GetPropertyInfo" & ComTraceIdSets(cPropertyIDSets, rgPropertyIDSets), _
        pvGetOwner(This).frGetPropertyInfo(cPropertyIDSets, rgPropertyIDSets, pcPropertyInfoSets, prgPropertyInfoSets, ppDescBuffer))
    Exit Function
EH:
    pvGetPropertyInfo = ComThunkError(STR_MODULE_NAME, "pvGetPropertyInfo")
End Function

Private Function pvSetProperties(ByVal This As LongPtr, ByVal cPropertySets As Long, ByVal rgPropertySets As LongPtr) As Long
    On Error GoTo EH
    pvSetProperties = ComTrace("IDBProperties.SetProperties", pvGetOwner(This).frSetProperties(cPropertySets, rgPropertySets))
    Exit Function
EH:
    pvSetProperties = ComThunkError(STR_MODULE_NAME, "pvSetProperties")
End Function

'=========================================================================
' Interface IDBInfo
'=========================================================================

Private Function pvGetKeywords(ByVal This As LongPtr, ByVal ppwszKeywords As LongPtr) As Long
    On Error GoTo EH
    pvGetKeywords = ComTrace("IDBInfo.GetKeywords", pvGetOwner(This).frGetKeywords(ppwszKeywords))
    Exit Function
EH:
    pvGetKeywords = ComThunkError(STR_MODULE_NAME, "pvGetKeywords")
End Function

Private Function pvGetLiteralInfo(ByVal This As LongPtr, ByVal cLiterals As Long, ByVal rgLiterals As LongPtr, ByVal pcLiteralInfo As LongPtr, ByVal prgLiteralInfo As LongPtr, ByVal ppCharBuffer As LongPtr) As Long
    On Error GoTo EH
    pvGetLiteralInfo = ComTrace("IDBInfo.GetLiteralInfo(" & cLiterals & ")", _
        pvGetOwner(This).frGetLiteralInfo(cLiterals, rgLiterals, pcLiteralInfo, prgLiteralInfo, ppCharBuffer))
    Exit Function
EH:
    pvGetLiteralInfo = ComThunkError(STR_MODULE_NAME, "pvGetLiteralInfo")
End Function

'=========================================================================
' Interface IDBCreateSession
'=========================================================================

Private Function pvCreateSession(ByVal This As LongPtr, ByVal pUnkOuter As LongPtr, ByVal riid As LongPtr, ByVal ppDBSession As LongPtr) As Long
    On Error GoTo EH
    pvCreateSession = ComTrace("IDBCreateSession.CreateSession(" & GetIidName(riid) & ")", _
        pvGetOwner(This).frCreateSession(pUnkOuter, riid, ppDBSession))
    Exit Function
EH:
    pvCreateSession = ComThunkError(STR_MODULE_NAME, "pvCreateSession")
End Function

'=========================================================================
' Interface IPersist
'=========================================================================

Private Function pvGetClassID(ByVal This As LongPtr, ByVal pClassID As LongPtr) As Long
    On Error GoTo EH
    pvGetClassID = ComTrace("IPersist.GetClassID", pvGetOwner(This).frGetClassID(pClassID))
    Exit Function
EH:
    pvGetClassID = ComThunkError(STR_MODULE_NAME, "pvGetClassID")
End Function
