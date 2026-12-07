Attribute VB_Name = "mdOsqDataSource"
'=========================================================================
'
' OledbSqlite
' Vtable thunks of the data source object (cOsqDataSource)
'
' IDBInitialize, IDBProperties, IDBInfo, IDBCreateSession and IPersist.
'
' Every thunk calls <owner>.frXxx(...) and, only when TraceEnabled(), logs
' the result with ComTrace(<interface.method>, hResult), so no trace text is
' built otherwise. An error handler turns a VB error into an HRESULT and
' IErrorInfo (ComThunkError), so no error reaches the consumer's C code and
' no dialog shows. The owner is found from This through the object header.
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
    pvInitialize = pvGetOwner(This).frInitialize()
    If TraceEnabled() Then
        ComTrace "IDBInitialize.Initialize", pvInitialize
    End If
    Exit Function
EH:
    pvInitialize = ComThunkError(STR_MODULE_NAME, "pvInitialize")
End Function

Private Function pvUninitialize(ByVal This As LongPtr) As Long
    On Error GoTo EH
    pvUninitialize = pvGetOwner(This).frUninitialize()
    If TraceEnabled() Then
        ComTrace "IDBInitialize.Uninitialize", pvUninitialize
    End If
    Exit Function
EH:
    pvUninitialize = ComThunkError(STR_MODULE_NAME, "pvUninitialize")
End Function

'=========================================================================
' Interface IDBProperties
'=========================================================================

Private Function pvGetProperties(ByVal This As LongPtr, ByVal cPropertyIDSets As Long, ByVal rgPropertyIDSets As LongPtr, ByVal pcPropertySets As LongPtr, ByVal prgPropertySets As LongPtr) As Long
    On Error GoTo EH
    pvGetProperties = pvGetOwner(This).frGetProperties(cPropertyIDSets, rgPropertyIDSets, pcPropertySets, prgPropertySets)
    If TraceEnabled() Then
        ComTrace "IDBProperties.GetProperties" & ComTraceIdSets(cPropertyIDSets, rgPropertyIDSets), pvGetProperties
    End If
    Exit Function
EH:
    pvGetProperties = ComThunkError(STR_MODULE_NAME, "pvGetProperties")
End Function

Private Function pvGetPropertyInfo(ByVal This As LongPtr, ByVal cPropertyIDSets As Long, ByVal rgPropertyIDSets As LongPtr, ByVal pcPropertyInfoSets As LongPtr, ByVal prgPropertyInfoSets As LongPtr, ByVal ppDescBuffer As LongPtr) As Long
    On Error GoTo EH
    pvGetPropertyInfo = pvGetOwner(This).frGetPropertyInfo(cPropertyIDSets, rgPropertyIDSets, pcPropertyInfoSets, prgPropertyInfoSets, ppDescBuffer)
    If TraceEnabled() Then
        ComTrace "IDBProperties.GetPropertyInfo" & ComTraceIdSets(cPropertyIDSets, rgPropertyIDSets), pvGetPropertyInfo
    End If
    Exit Function
EH:
    pvGetPropertyInfo = ComThunkError(STR_MODULE_NAME, "pvGetPropertyInfo")
End Function

Private Function pvSetProperties(ByVal This As LongPtr, ByVal cPropertySets As Long, ByVal rgPropertySets As LongPtr) As Long
    On Error GoTo EH
    pvSetProperties = pvGetOwner(This).frSetProperties(cPropertySets, rgPropertySets)
    If TraceEnabled() Then
        ComTrace "IDBProperties.SetProperties", pvSetProperties
    End If
    Exit Function
EH:
    pvSetProperties = ComThunkError(STR_MODULE_NAME, "pvSetProperties")
End Function

'=========================================================================
' Interface IDBInfo
'=========================================================================

Private Function pvGetKeywords(ByVal This As LongPtr, ByVal ppwszKeywords As LongPtr) As Long
    On Error GoTo EH
    pvGetKeywords = pvGetOwner(This).frGetKeywords(ppwszKeywords)
    If TraceEnabled() Then
        ComTrace "IDBInfo.GetKeywords", pvGetKeywords
    End If
    Exit Function
EH:
    pvGetKeywords = ComThunkError(STR_MODULE_NAME, "pvGetKeywords")
End Function

Private Function pvGetLiteralInfo(ByVal This As LongPtr, ByVal cLiterals As Long, ByVal rgLiterals As LongPtr, ByVal pcLiteralInfo As LongPtr, ByVal prgLiteralInfo As LongPtr, ByVal ppCharBuffer As LongPtr) As Long
    On Error GoTo EH
    pvGetLiteralInfo = pvGetOwner(This).frGetLiteralInfo(cLiterals, rgLiterals, pcLiteralInfo, prgLiteralInfo, ppCharBuffer)
    If TraceEnabled() Then
        ComTrace "IDBInfo.GetLiteralInfo(" & cLiterals & ")", pvGetLiteralInfo
    End If
    Exit Function
EH:
    pvGetLiteralInfo = ComThunkError(STR_MODULE_NAME, "pvGetLiteralInfo")
End Function

'=========================================================================
' Interface IDBCreateSession
'=========================================================================

Private Function pvCreateSession(ByVal This As LongPtr, ByVal pUnkOuter As LongPtr, ByVal riid As LongPtr, ByVal ppDBSession As LongPtr) As Long
    On Error GoTo EH
    pvCreateSession = pvGetOwner(This).frCreateSession(pUnkOuter, riid, ppDBSession)
    If TraceEnabled() Then
        ComTrace "IDBCreateSession.CreateSession(" & GetIidName(riid) & ")", pvCreateSession
    End If
    Exit Function
EH:
    pvCreateSession = ComThunkError(STR_MODULE_NAME, "pvCreateSession")
End Function

'=========================================================================
' Interface IPersist
'=========================================================================

Private Function pvGetClassID(ByVal This As LongPtr, ByVal pClassID As LongPtr) As Long
    On Error GoTo EH
    pvGetClassID = pvGetOwner(This).frGetClassID(pClassID)
    If TraceEnabled() Then
        ComTrace "IPersist.GetClassID", pvGetClassID
    End If
    Exit Function
EH:
    pvGetClassID = ComThunkError(STR_MODULE_NAME, "pvGetClassID")
End Function
